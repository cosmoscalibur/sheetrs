//! The base cell that the relative references of a name are written from.

use std::error::Error as StdError;
use std::io::{Cursor, Read as _, Write as _};

use sheetrs_core::{
    Cell, CellPos, Formula, FormulaGrammar, FormulaRef, NamedExpression, SharedMember, Value,
    ValueRef, Workbook,
};

#[test]
fn the_base_cell_of_a_name_is_written_and_read() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S 1").finish();
    workbook.set_formula_grammar(FormulaGrammar::OpenFormula);
    let name = NamedExpression {
        name: "here".to_owned(),
        scope: None,
        expression: "$'S 1'.$A2".to_owned(),
        base: CellPos { row: 4, col: 27 },
        base_sheet: 0,
        hidden: false,
    };
    workbook.define_name(name.clone());
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let read = sheetrs_ods::read(bytes)?;
    assert_eq!(read.names(), [name]);
    Ok(())
}

/// The oracle writes a name that is a reference and nothing else as a range with its address,
/// whatever form the model holds it in: an operation that rewrites one leaves it in brackets.
#[test]
fn a_name_that_is_a_reference_is_written_as_a_range() -> Result<(), Box<dyn StdError>> {
    let cases = [
        ("[$S1.$A$1:.$A$2]", "$'S1'.$A$1:.$A$2"),
        ("[$S1.$A:.$A]", "$'S1'.$A:.$A"),
        ("$S1.$1:.$2", "$S1.$1:.$2"),
        ("'S1'.$A$1", "'S1'.$A$1"),
        ("$A$1", "$A$1"),
        (".$A$1", ".$A$1"),
        ("$'P&L (+;)'.$A$1", "$'P&amp;L (+;)'.$A$1"),
    ];
    for (held, written) in cases {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("S1").finish();
        workbook.set_formula_grammar(FormulaGrammar::OpenFormula);
        workbook.define_name(NamedExpression {
            name: "here".to_owned(),
            scope: None,
            expression: held.to_owned(),
            base: CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
        let mut bytes = Cursor::new(Vec::new());
        sheetrs_ods::write(&workbook, &mut bytes)?;
        let mut archive = zip::ZipArchive::new(bytes)?;
        let mut content = String::new();
        archive
            .by_name("content.xml")?
            .read_to_string(&mut content)?;
        let element = format!(r#"table:cell-range-address="{written}""#);
        assert!(content.contains(&element), "{held}: {content}");
    }
    Ok(())
}

/// The oracle keeps as expressions a reference to another document, the error typed for a name and
/// a text that it did not read as a reference.
#[test]
fn a_name_that_is_no_range_of_the_document_stays_an_expression() -> Result<(), Box<dyn StdError>> {
    for held in ["['file:///tmp/x.ods'#$'S1'.A1]", "#REF!", ".$a$1"] {
        let mut workbook = Workbook::new();
        workbook.sheet_builder("S1").finish();
        workbook.set_formula_grammar(FormulaGrammar::OpenFormula);
        workbook.define_name(NamedExpression {
            name: "here".to_owned(),
            scope: None,
            expression: held.to_owned(),
            base: CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
        let mut bytes = Cursor::new(Vec::new());
        sheetrs_ods::write(&workbook, &mut bytes)?;
        let mut archive = zip::ZipArchive::new(bytes)?;
        let mut content = String::new();
        archive
            .by_name("content.xml")?
            .read_to_string(&mut content)?;
        assert!(
            content.contains("<table:named-expression "),
            "{held}: {content}"
        );
    }
    Ok(())
}

/// The oracle saves what a text of ODS leaves open with its parentheses closed.
#[test]
fn a_parenthesis_left_open_in_ods_is_closed_when_saved() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(
        CellPos { row: 0, col: 1 },
        &Cell {
            value: Value::Number(0.0),
            formula: Some(Formula::Text("of:=SUM([.A1]".to_owned())),
            stale: false,
        },
    )?;
    sheet.finish();
    workbook.set_formula_grammar(FormulaGrammar::OpenFormula);
    workbook.define_name(NamedExpression {
        name: "open".to_owned(),
        scope: None,
        expression: "SUM([$S1.$A$1]".to_owned(),
        base: CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let read = sheetrs_ods::read(bytes)?;
    let formula = read
        .sheet("S1")
        .and_then(|view| view.get(CellPos { row: 0, col: 1 }))
        .and_then(|cell| cell.to_cell().formula);
    assert_eq!(formula, Some(Formula::Text("of:=SUM([.A1])".to_owned())));
    assert_eq!(read.names()[0].expression, "SUM([$S1.$A$1])");
    Ok(())
}

/// The oracle moves the references of a shared formula that it cannot read to each cell of its
/// group, and writes each text in ODS.
#[test]
fn a_shared_formula_that_cannot_be_read_is_written_for_each_cell() -> Result<(), Box<dyn StdError>>
{
    let mut workbook = Workbook::new();
    let mut builder = workbook.sheet_builder("S1");
    let anchor = CellPos { row: 0, col: 3 };
    builder.load_view(
        anchor,
        &ValueRef::Number(0.0),
        Some(FormulaRef::Text("SUM(A1+$B$1+")),
        false,
        Some(SharedMember {
            group: 0,
            anchor_covers_itself: Some(true),
        }),
    )?;
    builder.set_shared_anchor(0, anchor);
    builder.load_view(
        CellPos { row: 2, col: 3 },
        &ValueRef::Number(0.0),
        Some(FormulaRef::Shared { index: 0 }),
        false,
        Some(SharedMember {
            group: 0,
            anchor_covers_itself: None,
        }),
    )?;
    builder.finish_loaded();
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let read = sheetrs_ods::read(bytes)?;
    let written = |row| {
        read.sheet("S1")
            .and_then(|view| view.get(CellPos { row, col: 3 }))
            .and_then(|cell| cell.to_cell().formula)
    };
    assert_eq!(
        written(0),
        Some(Formula::Text("of:=SUM([.A1]+[.$B$1]+)".to_owned()))
    );
    assert_eq!(
        written(2),
        Some(Formula::Text("of:=SUM([.A3]+[.$B$1]+)".to_owned()))
    );
    Ok(())
}

#[test]
fn the_print_area_of_a_sheet_is_written_on_its_table_and_read_from_it()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S 1").finish();
    workbook.set_formula_grammar(FormulaGrammar::Ooxml);
    workbook.define_name(NamedExpression {
        name: "Excel_BuiltIn_Print_Area".to_owned(),
        scope: Some(0),
        expression: "'S 1'!$A$1:$D$10".to_owned(),
        base: CellPos { row: 0, col: 0 },
        base_sheet: 0,
        hidden: false,
    });
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_ods::write(&workbook, &mut bytes)?;
    let mut content = String::new();
    zip::ZipArchive::new(&mut bytes)?
        .by_name("content.xml")?
        .read_to_string(&mut content)?;
    assert!(content.contains(r#"table:print-ranges="'S 1'.A1:'S 1'.D10""#));

    // Without the name, as the office writes a document of its own.
    let start = content
        .find("<table:named-expressions>")
        .ok_or("no names")?;
    let end = content.find("</table:named-expressions>").ok_or("no end")?;
    content.replace_range(start..end + "</table:named-expressions>".len(), "");
    let mut package = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    package.start_file("mimetype", options)?;
    package.write_all(b"application/vnd.oasis.opendocument.spreadsheet")?;
    package.start_file("content.xml", options)?;
    package.write_all(content.as_bytes())?;
    let read = sheetrs_ods::read(package.finish()?)?;
    let names: Vec<_> = read
        .names()
        .iter()
        .map(|name| (name.name.as_str(), name.scope, name.expression.as_str()))
        .collect();
    assert_eq!(names, []);
    let area = (CellPos { row: 0, col: 0 }, CellPos { row: 9, col: 3 });
    let setup = read
        .sheets()
        .next()
        .ok_or("no sheet")?
        .print_setup()
        .ok_or("no setup")?;
    assert_eq!(setup.areas, [area]);
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&read, &mut bytes)?;
    let mut workbook = String::new();
    zip::ZipArchive::new(&mut bytes)?
        .by_name("xl/workbook.xml")?
        .read_to_string(&mut workbook)?;
    assert!(workbook.contains(
        r#"<definedName name="_xlnm.Print_Area" localSheetId="0">'S 1'!$A$1:$D$10</definedName>"#
    ) || workbook.contains("&apos;S 1&apos;!$A$1:$D$10"));
    Ok(())
}

#[test]
fn the_repeated_rows_and_columns_of_a_sheet_are_written_around_them_and_read_back()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (row, col) in [(0, 0), (2, 1), (3, 2), (5, 3)] {
        sheet.set(
            CellPos { row, col },
            &Cell {
                value: Value::Number(f64::from(row + col)),
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    workbook.set_formula_grammar(FormulaGrammar::Ooxml);
    for expression in ["'S1'!$B:$C,'S1'!$3:$4", "'S1'!$8:$9"] {
        workbook.define_name_replacing(NamedExpression {
            name: "Excel_BuiltIn_Print_Titles".to_owned(),
            scope: Some(0),
            expression: expression.to_owned(),
            base: CellPos { row: 0, col: 0 },
            base_sheet: 0,
            hidden: false,
        });
        let mut bytes = Cursor::new(Vec::new());
        sheetrs_ods::write(&workbook, &mut bytes)?;
        let read = sheetrs_ods::read(bytes)?;
        let cells = |book: &Workbook| -> Vec<(CellPos, String)> {
            book.sheets()
                .flat_map(|sheet| {
                    sheet
                        .cells()
                        .filter(|(_, cell)| !matches!(cell.value, ValueRef::Empty))
                        .map(|(pos, cell)| (pos, format!("{:?}", cell.value)))
                        .collect::<Vec<_>>()
                })
                .collect()
        };
        assert_eq!(cells(&read), cells(&workbook), "{expression}");
        let setup = read
            .sheets()
            .next()
            .ok_or("no sheet")?
            .print_setup()
            .ok_or("no setup")?;
        let lines = if expression.contains('B') {
            (Some((1, 2)), Some((2, 3)))
        } else {
            (None, Some((7, 8)))
        };
        assert_eq!(
            (setup.title_columns, setup.title_rows),
            lines,
            "{expression}"
        );
    }
    Ok(())
}

#[test]
fn the_sheet_of_an_ods_says_how_it_is_printed_whatever_its_names_say()
-> Result<(), Box<dyn StdError>> {
    let mut package = zip::ZipWriter::new(Cursor::new(Vec::new()));
    let options = zip::write::SimpleFileOptions::default();
    package.start_file("mimetype", options)?;
    package.write_all(b"application/vnd.oasis.opendocument.spreadsheet")?;
    package.start_file("content.xml", options)?;
    // The print area of `S1` was changed and that of `S2` cleared after the names were made.
    package.write_all(
        br#"<office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0"><office:body><office:spreadsheet><table:table table:name="S1" table:print-ranges="S1.A1:S1.F12"><table:table-row><table:table-cell/></table:table-row><table:named-expressions><table:named-range table:name="Excel_BuiltIn_Print_Area" table:base-cell-address="$S1.$A$1" table:cell-range-address="$S1.$A$1:.$D$10"/></table:named-expressions></table:table><table:table table:name="S2"><table:table-row><table:table-cell/></table:table-row><table:named-expressions><table:named-range table:name="Excel_BuiltIn_Print_Area" table:base-cell-address="$S1.$A$1" table:cell-range-address="$S2.$A$1:.$C$3"/></table:named-expressions></table:table></office:spreadsheet></office:body></office:document-content>"#,
    )?;
    let read = sheetrs_ods::read(package.finish()?)?;
    let mut bytes = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&read, &mut bytes)?;
    let mut workbook = String::new();
    zip::ZipArchive::new(&mut bytes)?
        .by_name("xl/workbook.xml")?
        .read_to_string(&mut workbook)?;
    assert_eq!(
        workbook.matches("_xlnm.Print_Area").count(),
        1,
        "{workbook}"
    );
    assert!(workbook.contains("$A$1:$F$12"), "{workbook}");
    Ok(())
}
