use std::error::Error as StdError;
use std::io::Cursor;

use sheetrs_core::{
    Cell, CellPos, DateSystem, ErrorKind, Formula, SheetView, Value, Visibility, Workbook,
};
use sheetrs_xlsx::{Error, read};

mod common;
use common::{
    package, package_of_one_sheet, rels_xml, single_sheet_package_with, workbook_xml, worksheet_xml,
};

type TestResult = Result<(), Box<dyn StdError>>;

fn single_sheet_package(
    rows: &str,
    shared_strings: Option<&str>,
) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    single_sheet_package_with(rows, shared_strings, "")
}

/// A one-sheet package read back into a workbook.
fn single_sheet(rows: &str, shared_strings: Option<&str>) -> Result<Workbook, Box<dyn StdError>> {
    Ok(read(single_sheet_package(rows, shared_strings)?)?)
}

fn sheet_of(workbook: &Workbook) -> Result<SheetView<'_>, Box<dyn StdError>> {
    Ok(workbook.sheet("S1").ok_or("sheet S1 is missing")?)
}

/// The cell at `pos`, owned.
fn cell_at(sheet: &SheetView<'_>, pos: CellPos) -> Option<Cell> {
    sheet.get(pos).map(|view| view.to_cell())
}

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

/// A cell that stands for a formula whose result is stored, as a boolean or an error name.
fn implied(value: Value, formula: &str) -> Cell {
    Cell {
        value,
        formula: Some(Formula::Text(formula.to_owned())),
        stale: true,
    }
}

fn text(content: &str) -> Value {
    Value::Text(content.into())
}

#[test]
fn sheets_keep_order_names_visibility() -> TestResult {
    let workbook = three_sheets_of_the_1904_system()?;
    let summary: Vec<(&str, Visibility)> = workbook
        .sheets()
        .map(|sheet| (sheet.name(), sheet.visibility()))
        .collect();
    assert_eq!(
        summary,
        vec![
            ("S1", Visibility::Visible),
            ("S2", Visibility::Hidden),
            ("S3", Visibility::VeryHidden),
        ]
    );
    Ok(())
}

#[test]
fn the_date_system_of_the_workbook_is_read() -> TestResult {
    let workbook = three_sheets_of_the_1904_system()?;
    assert_eq!(workbook.date_system(), DateSystem::Date1904);
    Ok(())
}

/// A workbook of three sheets, the last two hidden, whose dates count from 1904.
fn three_sheets_of_the_1904_system() -> Result<Workbook, Box<dyn StdError>> {
    let empty_sheet = worksheet_xml("");
    let source = package(&[
        (
            "xl/workbook.xml",
            workbook_xml(
                r#"<sheet name="S1" sheetId="1" r:id="rId1"/><sheet name="S2" sheetId="2" state="hidden" r:id="rId2"/><sheet name="S3" sheetId="3" state="veryHidden" r:id="rId3"/>"#,
                r#"<workbookPr date1904="1"/>"#,
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            rels_xml(
                r#"<Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="worksheet" Target="/xl/worksheets/sheet2.xml"/><Relationship Id="rId3" Type="worksheet" Target="worksheets/sheet3.xml"/>"#,
            ),
        ),
        ("xl/worksheets/sheet1.xml", empty_sheet.clone()),
        ("xl/worksheets/sheet2.xml", empty_sheet.clone()),
        ("xl/worksheets/sheet3.xml", empty_sheet),
    ])?;
    Ok(read(source)?)
}

#[test]
fn the_date_system_is_1900_by_default() -> TestResult {
    let workbook = single_sheet("", None)?;
    assert_eq!(workbook.date_system(), DateSystem::Date1900);
    Ok(())
}

/// The workbook of one sheet with a cell of each type, and the shared string `hello`.
fn cells_of_every_type() -> Result<Workbook, Box<dyn StdError>> {
    single_sheet(
        r#"<row r="1"><c r="A1"><v>1.5</v></c><c r="B1" t="s"><v>0</v></c><c r="C1" t="b"><v>1</v></c><c r="D1" t="e"><v>#DIV/0!</v></c><c r="E1" t="inlineStr"><is><t>inline</t></is></c></row><row r="2"><c r="A2" t="str"><f>"x"&amp;"y"</f><v>xy</v></c><c r="B2"><f>A1*2</f><v>3</v></c><c r="C2" s="3"/><c r="D2"><v>0.30000000000000004</v></c></row>"#,
        Some("<si><t>hello</t></si>"),
    )
}

#[test]
fn a_number_is_read() -> TestResult {
    let workbook = cells_of_every_type()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(
        cell_at(&sheet, at(0, 0)),
        Some(constant(Value::Number(1.5)))
    );
    Ok(())
}

#[test]
fn a_shared_string_is_read() -> TestResult {
    let workbook = cells_of_every_type()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(cell_at(&sheet, at(0, 1)), Some(constant(text("hello"))));
    Ok(())
}

#[test]
fn an_inline_string_is_read() -> TestResult {
    let workbook = cells_of_every_type()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(cell_at(&sheet, at(0, 4)), Some(constant(text("inline"))));
    Ok(())
}

#[test]
fn a_boolean_and_an_error_are_read_with_the_formula_that_gives_them() -> TestResult {
    let workbook = cells_of_every_type()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(
        cell_at(&sheet, at(0, 2)),
        Some(implied(Value::Bool(true), "TRUE()"))
    );
    assert_eq!(
        cell_at(&sheet, at(0, 3)),
        Some(implied(Value::Error(ErrorKind::DivZero), "#DIV/0!"))
    );
    Ok(())
}

#[test]
fn a_formula_with_a_text_result_is_read_with_its_cached_text() -> TestResult {
    let workbook = cells_of_every_type()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(
        cell_at(&sheet, at(1, 0)),
        Some(Cell {
            value: text("xy"),
            formula: Some(Formula::Text(r#""x"&"y""#.to_owned())),
            stale: true,
        })
    );
    Ok(())
}

#[test]
fn a_formula_with_a_number_result_is_read_with_its_cached_number() -> TestResult {
    let workbook = cells_of_every_type()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(
        cell_at(&sheet, at(1, 1)),
        Some(Cell {
            value: Value::Number(3.0),
            formula: Some(Formula::Text("A1*2".to_owned())),
            stale: false,
        })
    );
    Ok(())
}

#[test]
fn a_cell_with_only_a_style_holds_nothing() -> TestResult {
    let workbook = cells_of_every_type()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(cell_at(&sheet, at(1, 2)), None);
    Ok(())
}

#[test]
fn a_number_is_read_to_the_last_bit() -> TestResult {
    let workbook = cells_of_every_type()?;
    let sheet = sheet_of(&workbook)?;
    let Some(Cell {
        value: Value::Number(sum),
        ..
    }) = cell_at(&sheet, at(1, 3))
    else {
        return Err("D2 is not a number".into());
    };
    assert_eq!(sum.to_bits(), (0.1_f64 + 0.2).to_bits());
    Ok(())
}

#[test]
fn shared_strings_join_rich_skip_phonetic() -> TestResult {
    let workbook = single_sheet(
        r#"<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c><c r="C1" t="s"><v>2</v></c><c r="D1" t="s"><v>3</v></c></row>"#,
        Some(
            r#"<si><t>hello</t></si><si><r><t>ab</t></r><r><rPr/><t xml:space="preserve"> cd</t></r></si><si><t>x</t><rPh sb="0" eb="1"><t>ignored</t></rPh></si><si><t>a &amp; b &#65;</t></si>"#,
        ),
    )?;
    let sheet = sheet_of(&workbook)?;
    let strings: Vec<Option<Value>> = (0..4)
        .map(|col| cell_at(&sheet, at(0, col)).map(|cell| cell.value))
        .collect();
    assert_eq!(
        strings,
        vec![
            Some(text("hello")),
            Some(text("ab cd")),
            Some(text("x")),
            Some(text("a & b A")),
        ]
    );
    Ok(())
}

fn sheet_with_a_shared_formula() -> Result<Workbook, Box<dyn StdError>> {
    single_sheet(
        r#"<row r="1"><c r="A1"><f t="shared" ref="A1:A2" si="0">B1+1</f><v>2</v></c></row><row r="2"><c r="A2"><f t="shared" si="0"/><v>3</v></c></row>"#,
        None,
    )
}

#[test]
fn the_anchor_of_a_shared_formula_keeps_its_text() -> TestResult {
    let workbook = sheet_with_a_shared_formula()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(
        cell_at(&sheet, at(0, 0)).and_then(|cell| cell.formula.clone()),
        Some(Formula::Text("B1+1".to_owned()))
    );
    Ok(())
}

#[test]
fn a_cell_of_a_shared_formula_records_its_group() -> TestResult {
    let workbook = sheet_with_a_shared_formula()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(
        cell_at(&sheet, at(1, 0)).and_then(|cell| cell.formula.clone()),
        Some(Formula::Shared { index: 0 })
    );
    Ok(())
}

#[test]
fn a_shared_formula_records_its_anchor() -> TestResult {
    let workbook = sheet_with_a_shared_formula()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(sheet.shared_anchor(0), Some(at(0, 0)));
    Ok(())
}

#[test]
fn unaddressed_cells_follow_previous() -> TestResult {
    let workbook = single_sheet(
        "<row><c><v>1</v></c><c><v>2</v></c></row><row><c><v>3</v></c></row>",
        None,
    )?;
    let sheet = sheet_of(&workbook)?;
    let numbers: Vec<(u32, u32, Value)> = sheet
        .cells()
        .map(|(pos, cell)| (pos.row, pos.col, cell.to_cell().value))
        .collect();
    assert_eq!(
        numbers,
        vec![
            (0, 0, Value::Number(1.0)),
            (0, 1, Value::Number(2.0)),
            (1, 0, Value::Number(3.0)),
        ]
    );
    Ok(())
}

#[test]
fn missing_worksheet_part_is_an_empty_sheet() -> TestResult {
    let source = package(&[
        (
            "xl/workbook.xml",
            workbook_xml(r#"<sheet name="S1" sheetId="1" r:id="rId1"/>"#, ""),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            rels_xml(r#"<Relationship Id="rId1" Type="worksheet" Target="worksheets/gone.xml"/>"#),
        ),
    ])?;
    // The oracle loads the sheet as an empty one when the part its relationship names is not there.
    let workbook = read(source)?;
    let sheet = workbook.sheet("S1").ok_or("the sheet")?;
    assert_eq!(sheet.extent(), None);
    Ok(())
}

#[test]
fn shared_string_index_outside_range_empty() -> TestResult {
    let cell = only_cell(
        &cell_xml(r#" t="s""#, "<v>5</v>"),
        Some("<si><t>a</t></si>"),
    )?;
    assert_eq!(cell, None);
    Ok(())
}
fn only_cell(rows: &str, shared_strings: Option<&str>) -> Result<Option<Cell>, Box<dyn StdError>> {
    let workbook = single_sheet(rows, shared_strings)?;
    Ok(cell_at(&sheet_of(&workbook)?, at(0, 0)))
}

fn cell_xml(attributes: &str, children: &str) -> String {
    format!(r#"<row r="1"><c r="A1"{attributes}>{children}</c></row>"#)
}

#[test]
fn empty_cache_keeps_formula() -> TestResult {
    let cell = only_cell(&cell_xml("", "<f>1+1</f><v></v>"), None)?;
    assert_eq!(
        cell,
        Some(Cell {
            value: Value::Empty,
            formula: Some(Formula::Text("1+1".to_owned())),
            stale: true,
        })
    );
    Ok(())
}

#[test]
fn empty_inline_string_holds_nothing() -> TestResult {
    let cell = only_cell(&cell_xml(r#" t="inlineStr""#, "<v>abc</v>"), None)?;
    assert_eq!(cell, None);
    Ok(())
}

#[test]
fn escapes_decode_in_a_shared_string() -> TestResult {
    let shared = only_cell(
        &cell_xml(r#" t="s""#, "<v>0</v>"),
        Some("<si><t>a_x000D_b_x005F_x</t></si>"),
    )?;
    assert_eq!(shared, Some(constant(text("a\rb_x"))));
    Ok(())
}

#[test]
fn escapes_decode_in_an_inline_string() -> TestResult {
    let inline = only_cell(
        &cell_xml(r#" t="inlineStr""#, "<is><t>_x0041__x0042_</t></is>"),
        None,
    )?;
    assert_eq!(inline, Some(constant(text("AB"))));
    Ok(())
}

#[test]
fn escapes_do_not_decode_in_the_text_of_a_result() -> TestResult {
    let result = only_cell(&cell_xml(r#" t="str""#, "<v>x_x000A_y</v>"), None)?;
    assert_eq!(result, Some(constant(text("x_x000A_y"))));
    Ok(())
}

#[test]
fn escape_lookalike_text_kept() -> TestResult {
    let kept = only_cell(
        &cell_xml(r#" t="inlineStr""#, "<is><t>_x00ZZ_ _x41_ _x0041</t></is>"),
        None,
    )?;
    assert_eq!(kept, Some(constant(text("_x00ZZ_ _x41_ _x0041"))));
    Ok(())
}

#[test]
fn date_typed_cells_become_serials() -> TestResult {
    let date = only_cell(&cell_xml(r#" t="d""#, "<v>2020-01-02</v>"), None)?;
    assert_eq!(date, Some(constant(Value::Number(43_832.0))));
    Ok(())
}

#[test]
fn date_typed_cells_that_are_not_dates_become_text() -> TestResult {
    let not_a_date = only_cell(&cell_xml(r#" t="d""#, "<v>abc</v>"), None)?;
    assert_eq!(not_a_date, Some(constant(text("abc"))));
    Ok(())
}
fn truncated_worksheet(content: &str) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    package(&[
        (
            "xl/workbook.xml",
            workbook_xml(r#"<sheet name="S1" sheetId="1" r:id="rId1"/>"#, ""),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            rels_xml(
                r#"<Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/>"#,
            ),
        ),
        ("xl/worksheets/sheet1.xml", content.to_owned()),
    ])
}

#[test]
fn worksheet_cut_tag_boundary_keeps_cells() -> TestResult {
    let source = truncated_worksheet(
        r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>1</v></c>"#,
    )?;
    let workbook = read(source)?;
    assert_eq!(
        cell_at(&sheet_of(&workbook)?, at(0, 0)),
        Some(constant(Value::Number(1.0)))
    );
    Ok(())
}

#[test]
fn invalid_address_acts_unaddressed() -> TestResult {
    let workbook = single_sheet(
        r#"<row r="1"><c r="A1"><v>1</v></c><c r="XFE1"><v>2</v></c><c><v>3</v></c></row>"#,
        None,
    )?;
    let numbers: Vec<(u32, u32, Value)> = sheet_of(&workbook)?
        .cells()
        .map(|(pos, cell)| (pos.row, pos.col, cell.to_cell().value))
        .collect();
    assert_eq!(
        numbers,
        vec![
            (0, 0, Value::Number(1.0)),
            (0, 1, Value::Number(2.0)),
            (0, 2, Value::Number(3.0)),
        ]
    );
    Ok(())
}

#[test]
fn a_row_past_the_end_of_the_sheet_is_dropped() -> TestResult {
    let past_the_end = single_sheet(
        r#"<row r="1"><c><v>1</v></c></row><row r="1048577"><c><v>2</v></c></row><row><c><v>3</v></c></row>"#,
        None,
    )?;
    assert_eq!(sheet_of(&past_the_end)?.len(), 1);
    Ok(())
}

#[test]
fn a_row_zero_is_dropped() -> TestResult {
    let row_zero = single_sheet(
        r#"<row r="2"><c><v>1</v></c></row><row r="0"><c><v>2</v></c></row><row><c><v>3</v></c></row>"#,
        None,
    )?;
    assert_eq!(sheet_of(&row_zero)?.len(), 2);
    Ok(())
}

#[test]
fn the_row_before_a_row_zero_keeps_its_place() -> TestResult {
    let row_zero = single_sheet(
        r#"<row r="2"><c><v>1</v></c></row><row r="0"><c><v>2</v></c></row><row><c><v>3</v></c></row>"#,
        None,
    )?;
    let sheet = sheet_of(&row_zero)?;
    assert_eq!(
        cell_at(&sheet, at(1, 0)),
        Some(constant(Value::Number(1.0)))
    );
    Ok(())
}

#[test]
fn a_row_without_an_address_takes_the_first_free_row() -> TestResult {
    let row_zero = single_sheet(
        r#"<row r="2"><c><v>1</v></c></row><row r="0"><c><v>2</v></c></row><row><c><v>3</v></c></row>"#,
        None,
    )?;
    let sheet = sheet_of(&row_zero)?;
    assert_eq!(
        cell_at(&sheet, at(0, 0)),
        Some(constant(Value::Number(3.0)))
    );
    Ok(())
}

#[test]
fn addressed_cell_keeps_place_off_sheet() -> TestResult {
    let workbook = single_sheet(r#"<row r="1048577"><c r="B2"><v>2</v></c></row>"#, None)?;
    assert_eq!(
        cell_at(&sheet_of(&workbook)?, at(1, 1)),
        Some(constant(Value::Number(2.0)))
    );
    Ok(())
}

#[test]
fn empty_value_holds_nothing_any_type() -> TestResult {
    for kind in [
        "",
        r#" t="n""#,
        r#" t="s""#,
        r#" t="b""#,
        r#" t="str""#,
        r#" t="e""#,
    ] {
        for value in ["<v></v>", "<v/>"] {
            let cell = only_cell(&cell_xml(kind, value), Some("<si><t>a</t></si>"))?;
            assert_eq!(cell, None, "{kind} {value}");
        }
    }
    Ok(())
}

#[test]
fn an_inline_string_in_a_numeric_cell_is_not_read() -> TestResult {
    let shared = Some("<si><t>a</t></si>");
    let numeric = only_cell(&cell_xml(r#" t="n""#, "<is><t>x</t></is>"), shared)?;
    assert_eq!(numeric, None);
    Ok(())
}

#[test]
fn an_inline_string_in_an_untyped_cell_is_not_read() -> TestResult {
    let shared = Some("<si><t>a</t></si>");
    let untyped = only_cell(&cell_xml("", "<is><t>x</t></is>"), shared)?;
    assert_eq!(untyped, None);
    Ok(())
}

#[test]
fn an_inline_string_in_a_shared_string_cell_is_not_read() -> TestResult {
    let shared = Some("<si><t>a</t></si>");
    let shared_cell = only_cell(&cell_xml(r#" t="s""#, "<v>0</v><is><t>x</t></is>"), shared)?;
    assert_eq!(shared_cell, Some(constant(text("a"))));
    Ok(())
}

#[test]
fn an_empty_inline_string_is_not_a_cell() -> TestResult {
    let shared = Some("<si><t>a</t></si>");
    let empty_inline = only_cell(&cell_xml(r#" t="inlineStr""#, "<is></is>"), shared)?;
    assert_eq!(empty_inline, None);
    Ok(())
}

#[test]
fn empty_shared_string_reads_empty() -> TestResult {
    for strings in ["<si/>", "<si><t></t></si>"] {
        let cell = only_cell(&cell_xml(r#" t="s""#, "<v>0</v>"), Some(strings))?;
        assert_eq!(cell, None, "{strings}");
    }
    Ok(())
}

#[test]
fn surrogate_pairs_combine_lone_one_ends_text() -> TestResult {
    let cell = only_cell(
        &cell_xml(
            r#" t="inlineStr""#,
            "<is><t>_xD83D__xDE00_ _xD83D_ _xDE00_</t></is>",
        ),
        None,
    )?;
    assert_eq!(cell, Some(constant(text("\u{1F600} "))));
    Ok(())
}

#[test]
fn leading_whitespace_skips() -> TestResult {
    let spaced = only_cell(
        &cell_xml(
            "",
            "<v>	 1
</v>",
        ),
        None,
    )?;
    assert_eq!(spaced, Some(constant(Value::Number(1.0))));
    Ok(())
}

#[test]
fn a_leading_nbsp_is_not_skipped() -> TestResult {
    let non_breaking = only_cell(&cell_xml("", "<v>&#160;1</v>"), None)?;
    assert_eq!(non_breaking, Some(constant(Value::Number(0.0))));
    Ok(())
}
#[test]
fn empty_workbook_root_has_the_default_sheet() -> TestResult {
    let source = package(&[
        ("xl/workbook.xml", "<workbook/>".to_owned()),
        ("xl/_rels/workbook.xml.rels", rels_xml("")),
    ])?;
    // The oracle loads a workbook with no sheet, or whose root is in no namespace, as a workbook
    // of one empty sheet called `Sheet1`.
    let workbook = read(source)?;
    let names: Vec<_> = workbook
        .sheets()
        .map(|sheet| sheet.name().to_owned())
        .collect();
    assert_eq!(names, ["Sheet1"]);
    assert_eq!(
        workbook.sheets().next().and_then(|sheet| sheet.extent()),
        None
    );
    Ok(())
}

fn sheet_with_rows_without_a_number() -> Result<Workbook, Box<dyn StdError>> {
    single_sheet(
        r#"<row r="3x"><c><v>1</v></c></row><row r="-1"><c><v>2</v></c></row><row><c><v>3</v></c></row>"#,
        None,
    )
}

#[test]
fn a_row_with_a_number_that_is_not_one_takes_the_next_row() -> TestResult {
    let workbook = sheet_with_rows_without_a_number()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(
        cell_at(&sheet, at(2, 0)),
        Some(constant(Value::Number(1.0)))
    );
    Ok(())
}

#[test]
fn a_row_minus_one_takes_the_row_after_the_last() -> TestResult {
    let workbook = sheet_with_rows_without_a_number()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(
        cell_at(&sheet, at(3, 0)),
        Some(constant(Value::Number(2.0)))
    );
    Ok(())
}

#[test]
fn a_row_without_a_number_takes_the_row_after_the_last() -> TestResult {
    let workbook = sheet_with_rows_without_a_number()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(
        cell_at(&sheet, at(4, 0)),
        Some(constant(Value::Number(3.0)))
    );
    Ok(())
}

fn formula_text_at(sheet: &SheetView<'_>, row: u32, col: u32) -> Option<Formula> {
    cell_at(sheet, at(row, col)).and_then(|cell| cell.formula)
}

fn sheet_with_an_array_over_a_formula() -> Result<Workbook, Box<dyn StdError>> {
    single_sheet(
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:B2">1+1</f><v>7</v></c><c r="B1"><v>5</v></c></row><row r="2"><c r="A2"><f>3+3</f><v>6</v></c></row>"#,
        None,
    )
}

#[test]
fn an_array_formula_fills_its_area() -> TestResult {
    let workbook = sheet_with_an_array_over_a_formula()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(sheet.len(), 4);
    Ok(())
}

#[test]
fn an_array_formula_gives_its_text_to_the_cells_of_its_area() -> TestResult {
    let workbook = sheet_with_an_array_over_a_formula()?;
    let sheet = sheet_of(&workbook)?;
    let array = Some(Formula::Text("1+1".to_owned()));
    for (row, col) in [(0, 0), (0, 1), (1, 1)] {
        assert_eq!(formula_text_at(&sheet, row, col), array);
    }
    Ok(())
}

#[test]
fn a_cell_that_holds_a_formula_is_replaced_by_the_array_formula_never_by_a_constant() -> TestResult
{
    let workbook = sheet_with_an_array_over_a_formula()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(
        formula_text_at(&sheet, 1, 0),
        Some(Formula::Text("3+3".to_owned()))
    );
    Ok(())
}

#[test]
fn array_foreign_ref_start_dropped() -> TestResult {
    for reference in [r#" ref="A2:A3""#, r#" ref="zz""#, ""] {
        let workbook = single_sheet(
            &format!(r#"<row r="1"><c r="A1"><f t="array"{reference}>1+1</f><v>7</v></c></row>"#),
            None,
        )?;
        assert_eq!(sheet_of(&workbook)?.len(), 0, "{reference}");
    }
    Ok(())
}

fn sheet_with_an_open_ended_array() -> Result<Workbook, Box<dyn StdError>> {
    single_sheet(
        r#"<row r="1"><c r="A1"><f t="array" ref="A1:B">1+1</f><v>7</v></c></row>"#,
        None,
    )
}

#[test]
fn an_open_ended_array_fills_only_its_first_row() -> TestResult {
    let workbook = sheet_with_an_open_ended_array()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(sheet.len(), 2);
    Ok(())
}

#[test]
fn an_open_ended_array_gives_its_text_to_the_first_cell() -> TestResult {
    let workbook = sheet_with_an_open_ended_array()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(
        formula_text_at(&sheet, 0, 0),
        Some(Formula::Text("1+1".to_owned()))
    );
    Ok(())
}

#[test]
fn an_open_ended_array_gives_its_text_to_the_second_cell() -> TestResult {
    let workbook = sheet_with_an_open_ended_array()?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(
        formula_text_at(&sheet, 0, 1),
        Some(Formula::Text("1+1".to_owned()))
    );
    Ok(())
}

#[test]
fn oversized_array_formula_refused() -> TestResult {
    let rows = r#"<row r="1"><c r="A1"><f t="array" ref="A1:XFD1048576">1+1</f></c></row>"#;
    let package = single_sheet_package_with(rows, None, "")?;
    assert!(matches!(
        read(package),
        Err(Error::TooLarge(sheetrs_core::LimitError::ArrayCells))
    ));
    Ok(())
}

#[test]
fn boolean_error_cells_carry_formula() -> TestResult {
    for (kind, stored, formula) in BOOLEAN_AND_ERROR_CELLS {
        let cell = only_cell(
            &cell_xml(&format!(r#" t="{kind}""#), &format!("<v>{stored}</v>")),
            None,
        )?
        .ok_or("cell")?;
        assert_eq!(
            cell.formula,
            formula.map(|text| Formula::Text(text.to_owned())),
            "{kind} {stored}"
        );
    }
    Ok(())
}

#[test]
fn boolean_error_cells_are_calculated_again_when_they_carry_a_formula() -> TestResult {
    for (kind, stored, formula) in BOOLEAN_AND_ERROR_CELLS {
        let cell = only_cell(
            &cell_xml(&format!(r#" t="{kind}""#), &format!("<v>{stored}</v>")),
            None,
        )?
        .ok_or("cell")?;
        assert_eq!(cell.stale, formula.is_some(), "{kind} {stored}");
    }
    Ok(())
}

/// The type of a cell, what it stores, and the formula that the reader gives it.
const BOOLEAN_AND_ERROR_CELLS: [(&str, &str, Option<&str>); 11] = [
    ("b", "1", Some("TRUE()")),
    ("b", "0", Some("FALSE()")),
    ("e", "#N/A", Some("#N/A")),
    ("e", " #div/0! ", Some("#DIV/0!")),
    ("e", "#SPILL!", Some("#SPILL!")),
    ("e", "x", Some("x")),
    ("e", "#GETTING_DATA", Some("#GETTING_DATA")),
    ("e", "#N/A!", Some("#N/A!")),
    ("e", "=1", Some("1")),
    ("e", "=", Some("")),
    ("e", " ", Some("")),
];

const ZERO_CACHE: &str = r#"<c r="A1"><f>1+1</f><v>0</v></c>"#;
const NUMBER_CACHE: &str = r#"<c r="B1"><f>1+1</f><v>7</v></c>"#;
const TEXT_CACHE: &str = r#"<c r="B1" t="str"><f>"a"</f><v>kept</v></c>"#;

/// Whether the first formula cell of a row that holds `cells` is stale, for a file written by
/// `application`.
fn distrusted(cells: &str, application: Option<&str>) -> Result<bool, Box<dyn StdError>> {
    let rows = format!(r#"<row r="1">{cells}</row>"#);
    let workbook = match application {
        Some(name) => read(package_of_one_sheet(&rows, None, "", Some(name), "")?)?,
        None => single_sheet(&rows, None)?,
    };
    let sheet = sheet_of(&workbook)?;
    let formula_cell = [0, 1]
        .into_iter()
        .find_map(|col| sheet.get(CellPos { row: 0, col }))
        .ok_or("no cell")?;
    Ok(formula_cell.stale)
}

#[test]
fn a_zero_cache_alone_is_stale() -> TestResult {
    assert!(distrusted(ZERO_CACHE, None)?);
    Ok(())
}

#[test]
fn a_zero_cache_beside_a_number_is_not_stale() -> TestResult {
    assert!(!distrusted(&format!("{ZERO_CACHE}{NUMBER_CACHE}"), None)?);
    Ok(())
}

#[test]
fn a_zero_cache_beside_a_text_is_stale() -> TestResult {
    assert!(distrusted(&format!("{ZERO_CACHE}{TEXT_CACHE}"), None)?);
    Ok(())
}

#[test]
fn a_zero_cache_beside_a_text_of_excel_is_not_stale() -> TestResult {
    assert!(!distrusted(
        &format!("{ZERO_CACHE}{TEXT_CACHE}"),
        Some("Microsoft Excel")
    )?);
    Ok(())
}

#[test]
fn a_text_cache_of_excel_is_not_stale() -> TestResult {
    assert!(!distrusted(TEXT_CACHE, Some("Microsoft Excel"))?);
    Ok(())
}

#[test]
fn the_zero_cache_beside_a_number_is_the_first_cell_and_is_not_stale() -> TestResult {
    let with_number = single_sheet(
        &format!(r#"<row r="1">{ZERO_CACHE}{NUMBER_CACHE}</row>"#),
        None,
    )?;
    let first = sheet_of(&with_number)?
        .get(CellPos { row: 0, col: 0 })
        .ok_or("A1 is missing")?;
    assert!(!first.stale);
    Ok(())
}

fn text_cache_is_stale(application: Option<&str>) -> Result<bool, Box<dyn StdError>> {
    let rows = r#"<row r="1"><c r="A1" t="str"><f>"a"</f><v>kept</v></c><c r="B1"><f>1+1</f><v>7</v></c></row>"#;
    let workbook = match application {
        Some(name) => read(package_of_one_sheet(rows, None, "", Some(name), "")?)?,
        None => single_sheet(rows, None)?,
    };
    Ok(sheet_of(&workbook)?
        .get(CellPos { row: 0, col: 0 })
        .ok_or("A1 is missing")?
        .stale)
}

#[test]
fn a_text_cache_of_no_application_is_stale() -> TestResult {
    assert!(text_cache_is_stale(None)?);
    Ok(())
}

#[test]
fn a_text_cache_of_an_unknown_application_is_stale() -> TestResult {
    assert!(text_cache_is_stale(Some("Other"))?);
    Ok(())
}

#[test]
fn a_text_cache_of_excel_is_trusted() -> TestResult {
    assert!(!text_cache_is_stale(Some("Microsoft Excel"))?);
    Ok(())
}

#[test]
fn a_text_cache_of_the_office_is_trusted() -> TestResult {
    assert!(!text_cache_is_stale(Some(
        "LibreOffice/26.2.5.2$Linux_X86_64"
    ))?);
    Ok(())
}

#[test]
fn shared_formula_text_cache_trusted() -> TestResult {
    let rows = concat!(
        r#"<row r="1"><c r="A1" t="str"><f t="shared" ref="A1:A2" si="0">"a"</f><v>kept</v></c>"#,
        r#"<c r="B1"><f t="shared" ref="B1:B2" si="1">1+1</f><v>7</v></c></row>"#,
        r#"<row r="2"><c r="A2" t="str"><f t="shared" si="0"/><v>kept</v></c>"#,
        r#"<c r="B2"><f t="shared" si="1"/><v>7</v></c></row>"#
    );
    let workbook = read(package_of_one_sheet(
        rows,
        None,
        "",
        Some("Microsoft Excel"),
        "",
    )?)?;
    let sheet = sheet_of(&workbook)?;
    let stale = |row: u32, col: u32| -> Result<bool, Box<dyn StdError>> {
        Ok(sheet
            .get(CellPos { row, col })
            .ok_or("a cell is missing")?
            .stale)
    };
    assert!(!stale(0, 0)? && !stale(1, 0)?);
    Ok(())
}

#[test]
fn shared_formula_number_cache_is_calculated_again() -> TestResult {
    let rows = concat!(
        r#"<row r="1"><c r="A1" t="str"><f t="shared" ref="A1:A2" si="0">"a"</f><v>kept</v></c>"#,
        r#"<c r="B1"><f t="shared" ref="B1:B2" si="1">1+1</f><v>7</v></c></row>"#,
        r#"<row r="2"><c r="A2" t="str"><f t="shared" si="0"/><v>kept</v></c>"#,
        r#"<c r="B2"><f t="shared" si="1"/><v>7</v></c></row>"#
    );
    let workbook = read(package_of_one_sheet(
        rows,
        None,
        "",
        Some("Microsoft Excel"),
        "",
    )?)?;
    let sheet = sheet_of(&workbook)?;
    let stale = |row: u32, col: u32| -> Result<bool, Box<dyn StdError>> {
        Ok(sheet
            .get(CellPos { row, col })
            .ok_or("a cell is missing")?
            .stale)
    };
    assert!(stale(0, 1)? && stale(1, 1)?);
    Ok(())
}

#[test]
fn one_cell_array_cm_does_not_spill() -> TestResult {
    let rows = r#"<row r="1"><c r="A1" cm="1"><f t="array" ref="A1">B1:B3</f><v>0</v></c><c r="C1"><f t="array" ref="C1">B1:B3</f><v>0</v></c></row>"#;
    let workbook = single_sheet(rows, None)?;
    let sheet = sheet_of(&workbook)?;
    // The office gives the first item only (`cm` is not a spill).
    assert_eq!(sheet.dynamic_arrays(), []);
    Ok(())
}

#[test]
fn a_cm_array_that_caches_a_value_error_spills() -> TestResult {
    let rows = r#"<row r="1"><c r="A1" t="e" cm="1"><f t="array" ref="A1">B1:B3</f><v>#VALUE!</v></c><c r="C1" t="e"><f t="array" ref="C1">B1:B3</f><v>#VALUE!</v></c><c r="E1" t="e" cm="1"><f t="array" ref="E1">B1:B3</f><v>#REF!</v></c><c r="G1" t="str" cm="1"><f t="array" ref="G1">B1:B3</f><v>#VALUE!</v></c></row>"#;
    let workbook = single_sheet(rows, None)?;
    let sheet = sheet_of(&workbook)?;
    assert_eq!(sheet.dynamic_arrays(), [CellPos { row: 0, col: 0 }]);
    Ok(())
}

#[test]
fn the_cells_of_the_ref_of_a_spilling_array_are_plain_cells() -> TestResult {
    let rows = r#"<row r="1"><c r="A1" t="e" cm="1"><f t="array" ref="A1:A2">B1:B3</f><v>#VALUE!</v></c></row><row r="2"><c r="A2"><v>9</v></c></row>"#;
    let workbook = single_sheet(rows, None)?;
    let sheet = sheet_of(&workbook)?;
    let below = sheet.get(CellPos { row: 1, col: 0 }).ok_or("no A2")?;
    assert_eq!(
        (below.value, below.formula),
        (sheetrs_core::ValueRef::Number(9.0), None)
    );
    Ok(())
}

#[test]
fn one_cell_array_cm_is_declared_dynamic() -> TestResult {
    let rows = r#"<row r="1"><c r="A1" cm="1"><f t="array" ref="A1">B1:B3</f><v>0</v></c><c r="C1"><f t="array" ref="C1">B1:B3</f><v>0</v></c></row>"#;
    let workbook = single_sheet(rows, None)?;
    let sheet = sheet_of(&workbook)?;
    // The file still says that the array is dynamic.
    assert_eq!(
        sheet.declared_dynamic_arrays(),
        [CellPos { row: 0, col: 0 }]
    );
    Ok(())
}

fn workbook_with_sheets(
    sheets: &str,
    relationships: &str,
) -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let sheet = r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData></worksheet>"#;
    package(&[
        ("xl/workbook.xml", workbook_xml(sheets, "")),
        ("xl/_rels/workbook.xml.rels", rels_xml(relationships)),
        ("xl/worksheets/sheet1.xml", sheet.to_owned()),
        ("xl/worksheets/sheet2.xml", sheet.to_owned()),
    ])
}

fn workbook_with_a_sheet_without_a_relationship() -> Result<Workbook, Box<dyn StdError>> {
    let source = workbook_with_sheets(
        r#"<sheet name="A" sheetId="1" r:id="rId1"/><sheet name="B" sheetId="2" r:id="rId9"/>"#,
        r#"<Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/>"#,
    )?;
    Ok(read(source)?)
}

#[test]
fn a_sheet_without_a_relationship_is_listed() -> TestResult {
    let workbook = workbook_with_a_sheet_without_a_relationship()?;
    let names: Vec<_> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    assert_eq!(names, ["A", "B"]);
    Ok(())
}

#[test]
fn a_sheet_without_a_relationship_is_empty() -> TestResult {
    let workbook = workbook_with_a_sheet_without_a_relationship()?;
    assert_eq!(workbook.sheets().nth(1).map(|view| view.len()), Some(0));
    Ok(())
}

#[test]
fn a_sheet_with_a_relationship_is_read() -> TestResult {
    let workbook = workbook_with_a_sheet_without_a_relationship()?;
    assert_eq!(workbook.sheets().next().map(|view| view.len()), Some(1));
    Ok(())
}

#[test]
fn sheet_names_unusable_repeated_replaced() -> TestResult {
    let source = workbook_with_sheets(
        r#"<sheet name="a/b" sheetId="1" r:id="rId1"/><sheet name="A" sheetId="2" r:id="rId2"/><sheet name="a" sheetId="3" r:id="rId2"/>"#,
        r#"<Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="worksheet" Target="worksheets/sheet2.xml"/>"#,
    )?;
    let workbook = read(source)?;
    let names: Vec<_> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    assert_eq!(names, ["Sheet2", "A", "a_2"]);
    Ok(())
}

#[test]
fn workbook_part_unknown_entity_refused() -> TestResult {
    let source = workbook_with_sheets(
        r#"<sheet name="a&foo;b" sheetId="1" r:id="rId1"/>"#,
        r#"<Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/>"#,
    );
    assert!(matches!(
        read(source?),
        Err(Error::Xml { part, .. }) if part == "xl/workbook.xml"
    ));
    Ok(())
}

/// `LibreOffice` reads up to the first thing that is not well-formed XML and keeps the cells that
/// were complete before it (`worksheet_part_variants_are_read_as_the_oracle_reads_them` measures it).
const MALFORMED_ROWS: [(&str, &str); 5] = [
    (
        "forbidden character",
        "<row r=\"2\"><c r=\"A2\" t=\"inlineStr\"><is><t>a\u{b}b</t></is></c><c r=\"B2\"><v>5</v></c></row>",
    ),
    (
        "forbidden reference",
        r#"<row r="2"><c r="A2" t="str"><v>a&#1;b</v></c><c r="B2"><v>5</v></c></row>"#,
    ),
    (
        "unknown entity",
        r#"<row r="2"><c r="A2" t="str"><v>a&foo;b</v></c><c r="B2"><v>5</v></c></row>"#,
    ),
    (
        "crossed end tag",
        r#"<row r="2"><c r="A2"><v>1</v></row></c><c r="B2"><v>5</v>"#,
    ),
    (
        "repeated attribute",
        r#"<row r="2"><c r="A2" r="B2"><v>1</v></c><c r="B2"><v>5</v></c></row>"#,
    ),
];

fn sheet_with_a_malformed_row(bad: &str) -> Result<Workbook, Box<dyn StdError>> {
    let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let first = r#"<row r="1"><c r="A1"><v>1</v></c></row>"#;
    let part =
        format!(r#"<worksheet xmlns="{main}"><sheetData>{first}{bad}</sheetData></worksheet>"#);
    Ok(read(truncated_worksheet(&part)?)?)
}

#[test]
fn a_malformed_part_keeps_the_cells_before_it() -> TestResult {
    for (name, bad) in MALFORMED_ROWS {
        let workbook = sheet_with_a_malformed_row(bad)?;
        let sheet = sheet_of(&workbook)?;
        assert_eq!(
            cell_at(&sheet, at(0, 0)),
            Some(constant(Value::Number(1.0))),
            "{name}"
        );
    }
    Ok(())
}

#[test]
fn a_malformed_part_drops_the_cell_that_is_malformed() -> TestResult {
    for (name, bad) in MALFORMED_ROWS {
        let workbook = sheet_with_a_malformed_row(bad)?;
        let sheet = sheet_of(&workbook)?;
        assert_eq!(cell_at(&sheet, at(1, 0)), None, "{name}");
    }
    Ok(())
}

#[test]
fn a_malformed_part_drops_the_cells_after_the_malformed_one() -> TestResult {
    for (name, bad) in MALFORMED_ROWS {
        let workbook = sheet_with_a_malformed_row(bad)?;
        let sheet = sheet_of(&workbook)?;
        assert_eq!(cell_at(&sheet, at(1, 1)), None, "{name}");
    }
    Ok(())
}

/// As the oracle reads them (`worksheet_part_variants_are_read_as_the_oracle_reads_them`): an element
/// of another namespace is not read, nor is anything inside it, whichever namespace the inside has.
fn sheet_with_foreign_elements() -> Result<sheetrs_core::Workbook, Box<dyn StdError>> {
    let main = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let part = format!(
        r#"<worksheet xmlns="{main}"><sheetData><row r="1"><c r="A1"><x:ext xmlns:x="urn:other"><v>9</v></x:ext></c><c r="B1"><x:ext xmlns:x="urn:other"><v>9</v></x:ext><v>1</v></c><c r="C1" t="inlineStr"><is><x:t xmlns:x="urn:other">a</x:t><t>b</t></is></c><c r="D1" t="inlineStr"><is><x:r xmlns:x="urn:other"><t>c</t></x:r></is></c></row></sheetData></worksheet>"#
    );
    Ok(read(truncated_worksheet(&part)?)?)
}

#[test]
fn a_value_inside_a_foreign_element_is_not_read() -> TestResult {
    let workbook = sheet_with_foreign_elements()?;
    assert_eq!(cell_at(&sheet_of(&workbook)?, at(0, 0)), None);
    Ok(())
}

#[test]
fn a_value_beside_a_foreign_element_is_read() -> TestResult {
    let workbook = sheet_with_foreign_elements()?;
    assert_eq!(
        cell_at(&sheet_of(&workbook)?, at(0, 1)),
        Some(constant(Value::Number(1.0)))
    );
    Ok(())
}

#[test]
fn an_inline_text_beside_a_foreign_text_is_read() -> TestResult {
    let workbook = sheet_with_foreign_elements()?;
    assert_eq!(
        cell_at(&sheet_of(&workbook)?, at(0, 2)),
        Some(constant(text("b")))
    );
    Ok(())
}

#[test]
fn an_inline_run_of_a_foreign_namespace_is_not_read() -> TestResult {
    let workbook = sheet_with_foreign_elements()?;
    assert_eq!(cell_at(&sheet_of(&workbook)?, at(0, 3)), None);
    Ok(())
}

#[test]
fn the_strict_namespace_is_read() -> TestResult {
    // `LibreOffice` reads the namespaces of Strict Open XML as the ones of Transitional, in the
    // worksheet, in the workbook part and in the types of the relationships (`strict_observations.tsv`:
    // `strict_all`, `strict_sheet_only`, `strict_workbook_only`, `strict_types_transitional_parts`).
    let transitional = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
    let strict = "http://purl.oclc.org/ooxml/spreadsheetml/main";
    let strict_rels = "http://purl.oclc.org/ooxml/officeDocument/relationships";
    let transitional_rels = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    for (case, workbook_ns, rels_ns, sheet_ns, type_ns) in [
        ("strict_all", strict, strict_rels, strict, strict_rels),
        (
            "strict_sheet_only",
            transitional,
            transitional_rels,
            strict,
            transitional_rels,
        ),
        (
            "strict_workbook_only",
            strict,
            strict_rels,
            transitional,
            strict_rels,
        ),
        (
            "strict_types_transitional_parts",
            transitional,
            transitional_rels,
            transitional,
            strict_rels,
        ),
    ] {
        let sheet = format!(
            r#"<worksheet xmlns="{sheet_ns}"><sheetData><row r="1"><c r="A1"><v>7</v></c></row></sheetData></worksheet>"#
        );
        let source = package(&[
            (
                "xl/workbook.xml",
                format!(
                    r#"<workbook xmlns="{workbook_ns}" xmlns:r="{rels_ns}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
                ),
            ),
            (
                "xl/_rels/workbook.xml.rels",
                format!(
                    r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{type_ns}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#
                ),
            ),
            ("xl/worksheets/sheet1.xml", sheet),
        ])?;
        let workbook = read(source)?;
        let sheet = sheet_of(&workbook)?;
        assert_eq!(sheet.name(), "S1", "{case}");
        assert_eq!(
            cell_at(&sheet, at(0, 0)),
            Some(constant(Value::Number(7.0))),
            "{case}"
        );
    }
    Ok(())
}

#[test]
fn text_starting_with_equals_is_not_a_formula() -> TestResult {
    let workbook = single_sheet(
        r#"<row r="1"><c r="A1" t="s"><v>0</v></c><c r="B1" t="s"><v>1</v></c></row>"#,
        Some(
            r#"<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><si><t>=}Pick yes</t></si><si><t>={1}</t></si></sst>"#,
        ),
    )?;
    let sheet = sheet_of(&workbook)?;
    let cell = cell_at(&sheet, at(0, 0)).ok_or("A1")?;
    assert_eq!(
        (cell.value, cell.formula),
        (Value::Text("=}Pick yes".into()), None)
    );
    let cell = cell_at(&sheet, at(0, 1)).ok_or("B1")?;
    assert_eq!(
        (cell.value, cell.formula),
        (Value::Text("={1}".into()), None)
    );
    Ok(())
}

#[test]
fn names_are_found_by_their_number() -> TestResult {
    // A formula of a cell that refers to a document no link names makes the office name the
    // document by the number; so does a quoted name of a sheet, and not a text.
    let workbook = single_sheet(
        r#"<row r="1"><c r="A1"><f>[1]Sheet1!A1+'[3]My Sheet'!B2</f><v>1</v></c><c r="B1"><f>CONCATENATE("[2]x")</f><v>1</v></c></row>"#,
        None,
    )?;
    let targets: Vec<_> = workbook
        .external_links()
        .iter()
        .map(|link| link.target.as_str())
        .collect();
    assert_eq!(targets, ["1", "3"]);
    Ok(())
}

#[test]
fn input_that_is_not_a_zip_package_refused() {
    let outcome = read(Cursor::new(b"this is not a package".to_vec()));
    assert!(matches!(outcome, Err(Error::Zip(_))));
}

#[test]
fn damaged_zip_package_refused() -> TestResult {
    let bytes = single_sheet_package_with(r#"<row r="1"><c r="A1"><v>1</v></c></row>"#, None, "")?
        .into_inner();
    // The central directory is at the end of the file: without it nothing can be found in it.
    let cut = bytes[..bytes.len() - 40].to_vec();
    assert!(matches!(read(Cursor::new(cut)), Err(Error::Zip(_))));
    Ok(())
}

#[test]
fn package_without_workbook_part_refused() -> TestResult {
    let source = package(&[("[Content_Types].xml", "<Types/>".to_owned())])?;
    assert!(matches!(
        read(source),
        Err(Error::MissingPart(part)) if part == "xl/workbook.xml"
    ));
    Ok(())
}
