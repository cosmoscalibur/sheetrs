//! The names of a workbook as they are written in XLSX.

use sheetrs_formula::exported_name;

#[test]
fn a_name_is_exported_as_the_office_writes_it_in_xlsx() {
    // Measured with `XNamed::setName` and a save as XLSX.
    let measured = [
        ("a b", "a_b"),
        (".x", "_.x"),
        ("a.b c", "a.b_c"),
        ("x!", "x_"),
        ("é ñ", "é_ñ"),
        ("$A", "_A"),
        ("1", "_1"),
        ("1x", "_1x"),
        ("A1", "_A1"),
        ("R1C1", "_R1C1"),
        ("R", "_R"),
        ("true", "_true"),
        ("ab:cd", "ab_cd"),
        ("A1B", "A1B"),
        ("x.y", "x.y"),
        ("sum", "sum"),
        ("_x", "_x"),
        ("", "_"),
    ];
    for (name, written) in measured {
        assert_eq!(exported_name(name), written, "{name:?}");
    }
}

#[test]
fn a_formula_is_saved_with_the_quotes_of_the_printer_of_the_office() {
    let sheets = ["S1", "S3", "Data", "Other", "a b", "it's"];
    let context = sheetrs_formula::Context {
        names: &[],
        sheets: Some(&sheets),
    };
    for (text, saved) in [
        ("S1!A1+1", "'S1'!A1+1"),
        ("'Data'!A1", "Data!A1"),
        ("'a b'!A1&\"'Data'!\"", "'a b'!A1&\"'Data'!\""),
        ("'it''s'!A1", "'it''s'!A1"),
        ("SUM(Data!A1:B2)", "SUM(Data!A1:B2)"),
        ("SUM(S3:Data!A1)", "SUM('S3:Data'!A1)"),
        ("SUM('Data:Other'!A1)", "SUM(Data:Other!A1)"),
        ("[1]S1!A1", "'[1]S1'!A1"),
        ("'[1]Data'!A1", "[1]Data!A1"),
        // The `!` of an error is not the one of a sheet, so the text is not printed again.
        ("ROUND(1.5)+#DIV/0!", "ROUND(1.5)+#DIV/0!"),
    ] {
        assert_eq!(sheetrs_formula::saved_ooxml(text, context), saved, "{text}");
    }
}

#[test]
fn a_name_with_a_combining_accent_or_a_middle_dot_is_read() {
    for (name, written) in [
        ("cafe\u{301}", "cafe\u{301}"),
        ("a\u{b7}b", "a\u{b7}b"),
        ("año\u{b7}1", "AÑO\u{b7}1"),
    ] {
        let names = [name];
        let context = sheetrs_formula::Context {
            names: &names,
            sheets: None,
        };
        let renamed = [(sheetrs_core::uppercase_name(name), "x_".to_owned())];
        assert_eq!(
            sheetrs_formula::rename_names(&format!("{written}*10"), context, &renamed).as_deref(),
            Some("x_*10"),
            "{name}"
        );
    }
}

#[test]
fn a_name_with_a_symbol_is_not_read_and_is_written_as_it_is() {
    let name = "a\u{20ac}";
    let names = [name];
    let context = sheetrs_formula::Context {
        names: &names,
        sheets: None,
    };
    assert!(sheetrs_formula::parse(name, sheetrs_formula::Dialect::Ooxml, context).is_err());
    assert_eq!(sheetrs_formula::written_name(name), name);
}

#[test]
fn a_union_of_what_is_no_reference_is_err_502_and_err_509_in_xlsx() {
    for (grammar, dialect, text, expected) in [
        (
            sheetrs_core::FormulaGrammar::OpenFormula,
            sheetrs_formula::Dialect::OpenFormula,
            "1~[.A1]",
            "Err:502",
        ),
        (
            sheetrs_core::FormulaGrammar::OpenFormula,
            sheetrs_formula::Dialect::OpenFormula,
            "#N/A~[.A1]",
            "#N/A",
        ),
        (
            sheetrs_core::FormulaGrammar::Ooxml,
            sheetrs_formula::Dialect::Ooxml,
            "(1,A1)",
            "Err:509",
        ),
    ] {
        let mut workbook = sheetrs_core::Workbook::new();
        workbook.set_formula_grammar(grammar);
        let context = sheetrs_formula::Context::default();
        let site = sheetrs_formula::Site {
            workbook: &workbook,
            sheet: 0,
            cell: sheetrs_core::CellPos { row: 0, col: 1 },
            now: 0.0,
            resolver: None,
        };
        let value = sheetrs_formula::parse(text, dialect, context)
            .map(|expression| sheetrs_formula::evaluate(&expression, &site));
        let expected = match expected {
            "#N/A" => sheetrs_core::ErrorKind::Na,
            code => sheetrs_core::ErrorKind::Other(code.into()),
        };
        assert_eq!(value, Ok(sheetrs_core::Value::Error(expected)), "{text}");
    }
}

#[test]
fn a_decimal_comma_locale_separates_the_items_of_a_table_reference_with_semicolons()
-> Result<(), Box<dyn std::error::Error>> {
    let pos = sheetrs_core::CellPos { row: 0, col: 0 };
    let mut workbook = sheetrs_core::Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.set(
        pos,
        &sheetrs_core::Cell {
            value: sheetrs_core::Value::Number(0.0),
            formula: Some(sheetrs_core::Formula::Text(
                "COUNTA(T[[#Headers],[c,d]])".into(),
            )),
            stale: false,
        },
    )?;
    sheet.finish();
    workbook.set_overrides(sheetrs_core::Overrides {
        locale: Some(sheetrs_core::Locale::from_tag("es-CO")?),
        ..sheetrs_core::Overrides::default()
    });
    assert_eq!(
        sheetrs_formula::formula_text(&workbook, 0, pos).as_deref(),
        Some("COUNTA(T[[#Headers];[c,d]])")
    );
    Ok(())
}

#[test]
fn a_separator_in_parentheses_is_a_union_only_between_references() {
    for (formula, shown) in [
        ("SUM((G9,H9,I9))", "SUM((G9~H9~I9))"),
        ("SUM((OFFSET(G9,0,0),H9))", "SUM((OFFSET(G9,0,0)~H9))"),
        ("SUM((G9 G9,(H9)))", "SUM((G9!G9~(H9)))"),
        ("SUM((INDEX(G9,1),H9))", "SUM((INDEX(G9,1),H9))"),
        ("SUM((G9,OFFSET(H9,0,0)))", "SUM((G9,OFFSET(H9,0,0)))"),
        ("SUM((G9,(H9,I9)))", "SUM((G9,(H9~I9)))"),
        ("SUM((G9,1))", "SUM((G9,1))"),
        ("SUM((G9,H9:I9 H9:H10))", "SUM((G9~H9:I9!H9:H10))"),
    ] {
        let expression = sheetrs_formula::parse(
            formula,
            sheetrs_formula::Dialect::Ooxml,
            sheetrs_formula::Context::default(),
        );
        assert_eq!(
            expression.map(|found| sheetrs_formula::print_native(&found)),
            Ok(shown.to_owned()),
            "{formula}"
        );
    }
}

#[test]
fn a_range_takes_the_ends_that_functions_give() -> Result<(), Box<dyn std::error::Error>> {
    let mut workbook = sheetrs_core::Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (col, number) in [(6, 5.0), (7, 7.0), (8, 11.0)] {
        sheet.set(
            sheetrs_core::CellPos { row: 8, col },
            &sheetrs_core::Cell {
                value: sheetrs_core::Value::Number(number),
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    let context = sheetrs_formula::Context::default();
    let site = sheetrs_formula::Site {
        workbook: &workbook,
        sheet: 0,
        cell: sheetrs_core::CellPos { row: 0, col: 0 },
        now: 0.0,
        resolver: None,
    };
    for (formula, sum) in [
        ("SUM(G9:INDEX(G9:I9,3))", 23.0),
        ("SUM(INDEX(G9:I9,1):I9)", 23.0),
        ("SUM(G9:OFFSET(G9,0,2))", 23.0),
        ("SUM(OFFSET(G9,0,1):I9)", 18.0),
        ("SUM(INDIRECT(\"G9\"):I9)", 23.0),
        ("SUM(G9:INDIRECT(\"I9\"))", 23.0),
        ("SUM((G9):H9)", 12.0),
        ("SUM(G9:(H9))", 12.0),
        ("SUM(IF(1,G9):I9)", 23.0),
        ("SUM(G9:CHOOSE(1,I9))", 23.0),
        ("SUM(INDEX(G9:I9,1):INDEX(G9:I9,2))", 12.0),
        ("SUM(G9:(H9,I9))", 23.0),
        ("SUM(G9:_xlfn.XLOOKUP(11,G9:I9,G9:I9))", 23.0),
        ("SUM(G9:IFERROR(1/0,I9))", 23.0),
        ("SUM(IFERROR(G9,H9):I9)", 23.0),
        ("SUM(G9:IFERROR((H9,I9),G9))", 23.0),
        ("SUM(IFERROR((G9,H9),I9):I9)", 23.0),
        ("SUM(G9:_xlfn.IFNA(I9,H9))", 23.0),
    ] {
        let value = sheetrs_formula::parse(formula, sheetrs_formula::Dialect::Ooxml, context)
            .map(|expression| sheetrs_formula::evaluate(&expression, &site));
        assert_eq!(value, Ok(sheetrs_core::Value::Number(sum)), "{formula}");
    }
    Ok(())
}

#[test]
fn a_range_with_an_end_that_gives_no_reference_is_not_read() {
    for (formula, read) in [
        ("SUM(G9:IF(1,I9))", false),
        ("SUM(G9:SUM(G9))", false),
        ("SUM(G9:XLOOKUP(1,G9,G9))", false),
        ("SUM(G9:n)", false),
        ("SUM(#REF!:INDEX(G9:I9,3))", true),
        ("SUM(INDEX(G9:I9,3):#REF!)", true),
        ("SUM((#REF!):H9)", true),
    ] {
        let context = sheetrs_formula::Context::default();
        let found = sheetrs_formula::parse(formula, sheetrs_formula::Dialect::Ooxml, context);
        assert_eq!(found.is_ok(), read, "{formula}");
    }
}

#[test]
fn a_sheet_of_ods_keeps_whether_it_has_a_dollar() -> Result<(), sheetrs_formula::Error> {
    let context = sheetrs_formula::Context {
        names: &[],
        sheets: Some(&["Data"]),
    };
    let dialect = sheetrs_formula::Dialect::OpenFormula;
    for text in [
        "[Data.A1]",
        "[$Data.A1]",
        "SUM([Data.A1:.B2])",
        "[Data.A1:Data.B2]",
    ] {
        let read = sheetrs_formula::parse(text, dialect, context)?;
        assert_eq!(sheetrs_formula::print(&read, dialect), text);
    }
    Ok(())
}

#[test]
fn a_range_of_a_sheet_that_is_not_there_keeps_its_text_as_a_name()
-> Result<(), sheetrs_formula::Error> {
    let context = sheetrs_formula::Context {
        names: &[],
        sheets: Some(&["Data"]),
    };
    let dialect = sheetrs_formula::Dialect::OpenFormula;
    for (text, written) in [
        ("SUM([$'a/b'.A1:.A2])", "SUM($'a/b'.A1:A2)"),
        ("SUM([$Data.B1:$no.A2])", "SUM($Data.B1:$no.A2)"),
        ("SUM([no.A:.A])", "SUM(no.A:A)"),
        ("SUM([.A1:$no.A2])", "SUM(A1:$no.A2)"),
        ("SUM([$'My x'.$A$1:.B2])", "SUM($'My x'.$A$1:B2)"),
        ("SUM([$no.1:.2])", "SUM($no.1:2)"),
        ("SUM([$'O''Brien'.A1:.A2])", "SUM($'O''Brien'.A1:A2)"),
        ("SUM([$'2024'.A1:.A2])", "SUM($'2024'.A1:A2)"),
    ] {
        // What is written is read again and stays.
        for text in [text, written] {
            let read = sheetrs_formula::parse(text, dialect, context)?;
            assert_eq!(sheetrs_formula::print(&read, dialect), written, "{text}");
        }
        let saved = format!("of:={text}");
        let exported =
            sheetrs_formula::translate(&saved, dialect, sheetrs_formula::Dialect::Ooxml, context);
        assert_eq!(exported.ok().as_deref(), Some(written), "{text}");
    }
    Ok(())
}

#[test]
fn a_name_that_is_defined_ends_a_range_on_either_side() -> Result<(), sheetrs_formula::Error> {
    let context = sheetrs_formula::Context {
        names: &["tax.q1", "tax.q4"],
        sheets: Some(&["Data"]),
    };
    let dialect = sheetrs_formula::Dialect::OpenFormula;
    for text in ["SUM(tax.q1:tax.q4)", "SUM([.A1]:tax.q4)", "tax.q1:[.A4]"] {
        let read = sheetrs_formula::parse(text, dialect, context)?;
        assert_eq!(sheetrs_formula::print(&read, dialect), text);
    }
    Ok(())
}
