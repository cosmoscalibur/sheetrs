//! The functions that split, convert and encode a text calculate what the oracle calculated.

use std::error::Error as StdError;

use sheetrs_core::{CellPos, NamedExpression, Value, Workbook};
use sheetrs_formula::{
    Context, Dialect, Site, evaluate, parse, parse_as_loaded, saved_ooxml, saved_ooxml_name,
    translate, unreadable_error,
};

mod common;

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/text_more_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/text_more_observations.tsv"
);

#[test]
fn functions_that_split_convert_and_encode_a_text_give_the_values_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let found = common::differences(INPUTS, TABLE, "text_more")?;
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// What `formula` gives in the first cell of `workbook`: a number or the text of an error.
fn shown(workbook: &Workbook, formula: &str) -> Result<String, Box<dyn StdError>> {
    let names: Vec<&str> = workbook.names().iter().map(|n| n.name.as_str()).collect();
    let context = Context {
        names: &names,
        sheets: None,
    };
    let parsed = parse(formula, Dialect::Ooxml, context)?;
    let site = Site {
        workbook,
        sheet: 0,
        cell: CellPos { row: 0, col: 0 },
        now: 45_000.0,
        resolver: None,
    };
    Ok(match evaluate(&parsed, &site) {
        Value::Number(number) => number.to_string(),
        Value::Error(kind) => kind.as_text().to_owned(),
        other => format!("{other:?}"),
    })
}

/// The oracle holds texts of up to 268435455 UTF-16 units, gives `Err:513` past that, also to a
/// concatenation, and `Err:502` to a count that does not fit 32 bits.
#[test]
fn a_text_longer_than_those_of_the_office_is_an_overflow() -> Result<(), Box<dyn StdError>> {
    let workbook = Workbook::new();
    for (formula, expected) in [
        (r#"LEN(REPT("a",100000001))"#, "100000001"),
        (r#"LEN(REPT("a",268435456))"#, "Err:513"),
        (r#"LEN(REPT("😀",134217728))"#, "Err:513"),
        (r#"LEN(REPT("a",200000000)&REPT("a",100000000))"#, "Err:513"),
        (r#"LEN(REPT("",2147483647))"#, "0"),
        (r#"LEN(REPT("",2147483648))"#, "Err:502"),
    ] {
        assert_eq!(shown(&workbook, formula)?, expected, "{formula}");
    }
    Ok(())
}

/// A name whose expression is not read gives the error of its text, as the oracle gives to a
/// name loaded from a file.
#[test]
fn a_name_that_is_not_read_gives_the_error_of_its_text() -> Result<(), Box<dyn StdError>> {
    for (expression, expected) in [
        ("1+", "Err:520"),
        ("SUM(1,*2)", "Err:510"),
        (")", "Err:508"),
        ("1,2", "Err:509"),
        ("\"a", "#NAME?"),
        ("(1", "1"),
        ("A1:", "Err:520"),
        ("#REF!+", "Err:520"),
        ("foo(", "#NAME?"),
        ("1 2", "Err:509"),
        ("}", "Err:508"),
        ("+", "Err:520"),
        ("%", "Err:520"),
        ("1}", "Err:508"),
        ("*%", "Err:510"),
        ("(%", "Err:520"),
        ("]", "Err:507"),
    ] {
        let mut workbook = Workbook::new();
        workbook.define_name(NamedExpression {
            name: "n".to_owned(),
            scope: None,
            expression: expression.to_owned(),
            hidden: false,
            base: CellPos { row: 0, col: 0 },
            base_sheet: 0,
        });
        assert_eq!(shown(&workbook, "n")?, expected, "{expression}");
    }
    Ok(())
}

/// The same errors as those of a name, for the formula of a cell.
#[test]
fn a_brace_a_bracket_or_a_percent_out_of_place_has_the_error_of_the_oracle() {
    for (text, expected) in [("}", "Err:508"), ("1]", "Err:507"), ("%1", "Err:520")] {
        assert_eq!(
            unreadable_error(text, Dialect::Ooxml),
            Some(expected),
            "{text}"
        );
    }
}

const A1: CellPos = CellPos { row: 0, col: 0 };

/// The oracle closes the parentheses that a formula leaves open when it saves it, in both
/// grammars.
#[test]
fn a_formula_is_saved_with_its_parentheses_closed() -> Result<(), Box<dyn StdError>> {
    assert_eq!(saved_ooxml("SUM(1,(2", Context::default()), "SUM(1,(2))");
    assert_eq!(
        translate(
            "(1",
            Dialect::Ooxml,
            Dialect::OpenFormula,
            Context::default()
        )?,
        "of:=(1)"
    );
    assert_eq!(saved_ooxml("ROUND(A1+", Context::default()), "ROUND(A1+)");
    assert_eq!(
        saved_ooxml("SUM(\")\",B1", Context::default()),
        "SUM(\")\",B1)"
    );
    // After a quote left open the closing one is inside the text; a bracket left open is kept.
    assert_eq!(saved_ooxml("SUM(\"abc", Context::default()), "SUM(\"abc)");
    assert_eq!(
        saved_ooxml("SUM(Table1[Col", Context::default()),
        "SUM(Table1[Col"
    );
    assert_eq!(
        saved_ooxml("SUM(Table1[a'[])", Context::default()),
        "SUM(Table1[a'[])"
    );
    assert_eq!(
        saved_ooxml_name("SUM($A$1", A1, None, Context::default()),
        "SUM($A$1)"
    );
    Ok(())
}

/// The oracle reads 98 parentheses one inside another and gives `Err:514` for more, which also
/// keeps a text of thousands of them from exhausting the stack.
#[test]
fn parentheses_are_read_one_inside_another_as_far_as_the_oracle_does() {
    let nested = |depth: usize| "SUM(".repeat(depth) + "1" + &")".repeat(depth);
    assert_eq!(
        unreadable_error(&nested(99), Dialect::Ooxml),
        Some("Err:514")
    );
    assert!(parse(&nested(98), Dialect::Ooxml, Context::default()).is_ok());
    assert!(parse(&nested(99), Dialect::Ooxml, Context::default()).is_err());
    let open = "(".repeat(100_000) + "1";
    assert_eq!(
        saved_ooxml_name(&open, A1, None, Context::default()).len(),
        200_001
    );
}

/// The oracle closes a brace left open and then the parentheses, and gives `Err:512` when the
/// closed text is not read either.
#[test]
fn a_brace_left_open_is_closed_before_the_parentheses() -> Result<(), Box<dyn StdError>> {
    for (text, saved) in [
        ("SUM({1", "SUM({1})"),
        ("1+{2", "1+{2}"),
        ("SUM({1,(2", "SUM({1,(2}))"),
    ] {
        assert_eq!(saved_ooxml(text, Context::default()), saved);
    }
    assert!(parse_as_loaded("SUM({1,2", Dialect::Ooxml, Context::default()).is_ok());
    for (text, error) in [
        ("SUM({1,", "Err:512"),
        ("{", "Err:512"),
        ("SUM({", "Err:512"),
        ("1+{", "Err:512"),
        ("SUM({1,(2", "Err:512"),
        ("{1+{2", "Err:533"),
    ] {
        assert!(
            parse_as_loaded(text, Dialect::Ooxml, Context::default()).is_err(),
            "{text}"
        );
        assert_eq!(
            unreadable_error(text, Dialect::Ooxml),
            Some(error),
            "{text}"
        );
    }
    for (text, written) in [
        ("({1)", "of:=({1)}"),
        ("SUM({1)", "of:=SUM({1)}"),
        ("{1+", "of:={1+}"),
        ("{1+{2", "of:={1+{2}"),
        ("SUM({1;", "of:=SUM({1|})"),
    ] {
        assert_eq!(
            translate(
                text,
                Dialect::Ooxml,
                Dialect::OpenFormula,
                Context::default()
            )?,
            written
        );
    }
    assert_eq!(
        translate(
            "of:=SUM({1",
            Dialect::OpenFormula,
            Dialect::Ooxml,
            Context::default()
        )?,
        "SUM({1})"
    );
    Ok(())
}

/// A call that ends in a separator is closed and written by its tree, as the oracle writes it.
#[test]
fn a_call_left_open_after_a_separator_is_translated_as_the_oracle_writes_it()
-> Result<(), Box<dyn StdError>> {
    let context = Context {
        names: &[],
        sheets: Some(&["Sheet1"]),
    };
    for (text, written) in [
        ("SUM(Sheet1!A1,", "of:=SUM([$Sheet1.A1];)"),
        ("ROUND(1.50,", "of:=ROUND(1.5;)"),
    ] {
        assert_eq!(
            translate(text, Dialect::Ooxml, Dialect::OpenFormula, context)?,
            written
        );
    }
    Ok(())
}

#[test]
fn a_separator_outside_parentheses_and_a_quote_left_open_have_their_errors() {
    for (text, error) in [
        ("1,2", "Err:509"),
        ("1,*2", "Err:509"),
        ("1,(2", "Err:509"),
        ("1,2)", "Err:508"),
        ("1+,2", "Err:511"),
        ("\"a", "#NAME?"),
        ("SUM(\"a", "#NAME?"),
        ("*\"a", "Err:510"),
        ("1 \"a", "Err:509"),
        ("1\"a", "Err:509"),
        ("1% \"a", "Err:509"),
        ("{1} \"a", "Err:509"),
        ("(1 \"a", "Err:508"),
        ("Table1[Col]&\"a", "Err:509"),
        ("1+'x", "#NAME?"),
    ] {
        assert_eq!(
            sheetrs_formula::unreadable_error(text, sheetrs_formula::Dialect::Ooxml),
            Some(error),
            "{text}"
        );
    }
}

#[test]
fn a_quoted_run_of_sheets_is_translated_to_ods_as_a_3d_reference() -> Result<(), Box<dyn StdError>>
{
    let context = Context {
        names: &[],
        sheets: Some(&["S1", "S2", "S 3"]),
    };
    for (text, written) in [
        ("SUM('S1:S2'!A1)", "of:=SUM([$'S1'.A1:$'S2'.A1])"),
        ("SUM(S2:'S 3'!A1:B2)", "of:=SUM([$'S2'.A1:'S 3'.B2])"),
        ("SUM('S2:S 3'!A1:B2)", "of:=SUM([$'S2'.A1:$'S 3'.B2])"),
    ] {
        assert_eq!(
            translate(text, Dialect::Ooxml, Dialect::OpenFormula, context)?,
            written
        );
    }
    Ok(())
}
