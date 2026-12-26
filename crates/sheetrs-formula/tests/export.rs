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
