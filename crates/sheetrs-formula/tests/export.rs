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
