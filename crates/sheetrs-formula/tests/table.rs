//! The printer writes formulas as the oracle saved them.

use std::error::Error as StdError;
use std::fs;
use std::path::Path;

use sheetrs_formula::{Context, Dialect, parse, print};

const DATA: &str = concat!(env!("CARGO_MANIFEST_DIR"), "/../sheetrs-testkit/data");
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/formula_observations.tsv"
);

/// The open defects of the writing of formulas, as (input, grammar), from the files
/// `formula_open_defects_*.tsv` (one for each cause); see `docs/specs/formulas/text.md`.
fn open_defects() -> Result<Vec<(String, String)>, Box<dyn StdError>> {
    sheetrs_testkit::defects::rows(Path::new(DATA), "formula")?
        .into_iter()
        .map(|row| {
            row.split_once('\t')
                .map(|(input, grammar)| (input.to_owned(), grammar.to_owned()))
                .ok_or_else(|| format!("not a row: {row:?}").into())
        })
        .collect()
}

/// The names the workbook of the observations defines.
const NAMES: &[&str] = &["N1", "rng"];

/// The sheets of the workbook of the observations, in their order.
fn sheets() -> Vec<&'static str> {
    ["S1", "Hoja 2"]
        .into_iter()
        .chain(sheetrs_testkit::formulas::EXTRA_SHEETS.iter().copied())
        .collect()
}

#[test]
fn formulas_are_written_as_the_oracle_writes_them() -> Result<(), Box<dyn StdError>> {
    let table = fs::read_to_string(TABLE)?;
    let sheets = sheets();
    let context = Context {
        names: NAMES,
        sheets: Some(&sheets),
    };
    let open_defects = open_defects()?;
    let mut differences = Vec::new();
    let mut still_differ: Vec<(&str, &str)> = Vec::new();
    for line in table.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [input, xlsx, ods, _value] = fields.as_slice() else {
            return Err(format!("not a row: {line:?}").into());
        };
        // The text as the reader of XLSX keeps it: a `#REF!` that is a name not found is `#ref!`.
        let loaded = sheetrs_formula::loaded_ooxml(input);
        let (written_xlsx, written_ods) = match parse(&loaded, Dialect::Ooxml, context) {
            Ok(expression) => (
                print(&expression, Dialect::Ooxml),
                format!("of:={}", print(&expression, Dialect::OpenFormula)),
            ),
            // A formula that cannot be read is saved as it was written.
            Err(_) => ((*input).to_owned(), format!("of:={input}")),
        };
        let known = |dialect: &str| {
            open_defects
                .iter()
                .any(|(listed, grammar)| listed == input && grammar == dialect)
        };
        if written_xlsx != *xlsx {
            if known("xlsx") {
                still_differ.push((input, "xlsx"));
            } else {
                differences.push(format!(
                    "xlsx {input:?}: oracle {xlsx:?}, written {written_xlsx:?}"
                ));
            }
        }
        if written_ods != *ods {
            if known("ods") {
                still_differ.push((input, "ods"));
            } else {
                differences.push(format!(
                    "ods  {input:?}: oracle {ods:?}, written {written_ods:?}"
                ));
            }
        }
    }
    // An open defect that is written as the oracle saved it leaves the list.
    for (input, dialect) in &open_defects {
        if !still_differ.contains(&(input.as_str(), dialect.as_str())) {
            differences.push(format!(
                "{input:?} in {dialect} is listed as an open defect and is written as the oracle"
            ));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

#[test]
fn ods_formulas_are_read_and_written_in_both_grammars() -> Result<(), Box<dyn StdError>> {
    let open_defects = open_defects()?;
    let table = fs::read_to_string(TABLE)?;
    let sheets = sheets();
    let context = Context {
        names: NAMES,
        sheets: Some(&sheets),
    };
    let mut differences = Vec::new();
    for line in table.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [input, xlsx, ods, _value] = fields.as_slice() else {
            return Err(format!("not a row: {line:?}").into());
        };
        // Only the formulas that can be read were saved as formulas. The names of the functions that
        // the office does not know in XLSX and that ODS does (`multiple.operations`) are known when read from
        // ODS, whatever the case: `ods_function_names_are_read_whatever_their_case`.
        if parse(input, Dialect::Ooxml, context).is_err()
            || open_defects.iter().any(|(listed, _)| listed == input)
            || *input == "1 2"
            || ["MULTIPLE.OPERATIONS(", "COM.MICROSOFT.CONCAT("]
                .iter()
                .any(|name| input.to_ascii_uppercase().starts_with(name))
        {
            continue;
        }
        let Some(text) = ods.strip_prefix("of:=") else {
            differences.push(format!("{input:?}: no formula in ODS"));
            continue;
        };
        let in_ods = Context {
            names: &["_N1", "rng"],
            sheets: Some(&sheets),
        };
        match parse(text, Dialect::OpenFormula, in_ods) {
            Ok(expression) => {
                let (to_xlsx, to_ods) = (
                    print(&expression, Dialect::Ooxml),
                    print(&expression, Dialect::OpenFormula),
                );
                if to_xlsx != *xlsx {
                    differences.push(format!(
                        "to xlsx {ods:?}: oracle {xlsx:?}, written {to_xlsx:?}"
                    ));
                }
                if to_ods != text {
                    differences.push(format!("to ods  {ods:?}: written {to_ods:?}"));
                }
            }
            Err(_) => differences.push(format!("{ods:?} cannot be read")),
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

/// A run of sheets with an end that is not a sheet of the workbook is a name that is not found,
/// and calculates what the oracle calculated for it, in XLSX and read back from ODS.
#[test]
fn a_run_of_sheets_with_an_unknown_end_calculates_as_the_oracle_does()
-> Result<(), Box<dyn StdError>> {
    const RUNS: &[&str] = &[
        "rng:Sheet1!A1:B2",
        "N1:S1!A1",
        "SUM(rng:S1!A1:B2)",
        "nosuch:S1!A1",
        "S1:nosuch!A1",
        "'nosuch':S1!A1",
        "S1:'no such'!A1",
        "nosuch:S1!A:A",
        "nosuch:S1!#REF!",
        "'nosuch':S1!1:1",
    ];
    let table = fs::read_to_string(TABLE)?;
    let rows: Vec<(&str, &str, &str)> = table
        .lines()
        .filter_map(|line| {
            let fields: Vec<&str> = line.split('\t').collect();
            match fields.as_slice() {
                [input, _, ods, value] if RUNS.contains(input) => Some((*input, *ods, *value)),
                _ => None,
            }
        })
        .collect();
    assert_eq!(rows.len(), RUNS.len());
    let workbook =
        sheetrs_testkit::formulas::fixture(&[], sheetrs_core::DateSystem::Date1900, true)?;
    let sheets = sheets();
    let context = Context {
        names: NAMES,
        sheets: Some(&sheets),
    };
    let site = sheetrs_formula::Site {
        workbook: &workbook,
        sheet: 0,
        cell: sheetrs_core::CellPos { row: 0, col: 3 },
        now: 46_000.5,
        resolver: None,
    };
    for (input, ods, value) in rows {
        let expected = sheetrs_testkit::formulas::observed_value(value);
        let from_xlsx = parse(input, Dialect::Ooxml, context)?;
        assert_eq!(
            sheetrs_formula::evaluate(&from_xlsx, &site),
            expected,
            "{input}"
        );
        let text = ods.strip_prefix("of:=").ok_or("no formula in ODS")?;
        let from_ods = parse(text, Dialect::OpenFormula, context)?;
        assert_eq!(
            sheetrs_formula::evaluate(&from_ods, &site),
            expected,
            "{text}"
        );
    }
    Ok(())
}

/// A reference in brackets with `#REF!` in place of a column, a row or a cell is lost, as the
/// oracle loads it.
#[test]
fn a_lost_reference_in_brackets_is_written_as_the_error() -> Result<(), Box<dyn StdError>> {
    let sheets = sheets();
    let context = Context {
        names: NAMES,
        sheets: Some(&sheets),
    };
    for (text, written) in [
        ("[.#REF!]+1", "#REF!+1"),
        ("[.#REF!#REF!]", "#REF!"),
        ("[.A#REF!]", "#REF!"),
        ("[.#REF!1]", "#REF!"),
        ("[.$#REF!$1]", "#REF!"),
        ("[$S1.#REF!]", "#REF!"),
        ("[$S1.A#REF!]", "#REF!"),
        ("[$'Hoja 2'.#REF!]", "#REF!"),
        ("[#REF!.A1]", "#REF!"),
        ("[$#REF!.#REF!#REF!]", "#REF!"),
        ("SUM([.A1:.#REF!])", "SUM(#REF!)"),
        ("SUM([.A#REF!:.B2])", "SUM(#REF!)"),
        ("SUM([.#REF!#REF!:.#REF!#REF!])", "SUM(#REF!)"),
        ("SUM([.#REF!:.A1])", "SUM(#REF!)"),
    ] {
        let expression = parse(text, Dialect::OpenFormula, context)?;
        assert_eq!(print(&expression, Dialect::Ooxml), written, "{text}");
    }
    // A sheet that the workbook has not makes the formula be written from its text.
    let mixed = sheetrs_formula::translate(
        "of:=[.#REF!]+[$Gone.A1]",
        Dialect::OpenFormula,
        Dialect::Ooxml,
        context,
    )?;
    assert_eq!(mixed, "#REF!+#REF!");
    Ok(())
}

/// A function name written in ODS is read whatever its case, and a name that ODS does not give to a
/// function (`TABLE`, `STDEV.S`, `CONCAT`) is not found: the formulas are the ones of
/// `observe_ods_function_case.py`, each with whether the oracle found the function.
#[test]
fn ods_function_names_are_read_whatever_their_case() -> Result<(), Box<dyn StdError>> {
    const CASES: &[(&str, bool)] = &[
        ("SUM(1)", true),
        ("sum(1)", true),
        ("Sum(1)", true),
        ("MULTIPLE.OPERATIONS([.A1];[.B1];[.C1])", true),
        ("multiple.operations([.A1];[.B1];[.C1])", true),
        ("Multiple.Operations([.A1];[.B1];[.C1])", true),
        ("COM.MICROSOFT.CONCAT([.A1])", true),
        ("com.microsoft.concat([.A1])", true),
        ("Com.Microsoft.Concat([.A1])", true),
        ("COM.MICROSOFT.STDEV.S([.A1:.A3])", true),
        ("com.microsoft.stdev.s([.A1:.A3])", true),
        ("STDEV.S([.A1:.A3])", false),
        ("stdev.s([.A1:.A3])", false),
        ("CONCAT([.A1])", false),
        ("concat([.A1])", false),
        ("ISFORMULA([.A1])", true),
        ("isformula([.A1])", true),
        ("FORMULA([.A1])", true),
        ("formula([.A1])", true),
        ("LOG10(100)", true),
        ("log10(100)", true),
        ("ATAN2(1;1)", true),
        ("atan2(1;1)", true),
        ("NOSUCH(1)", false),
        ("nosuch(1)", false),
        ("TABLE([.A1];[.B1];[.C1])", false),
        ("table([.A1];[.B1];[.C1])", false),
    ];
    let sheets = sheets();
    let context = Context {
        names: NAMES,
        sheets: Some(&sheets),
    };
    for (text, known) in CASES {
        let expression = parse(text, Dialect::OpenFormula, context)?;
        let found = matches!(
            expression.kind,
            sheetrs_formula::ast::Kind::Call {
                function: sheetrs_formula::ast::Function::Known(_),
                ..
            }
        );
        assert_eq!(found, *known, "{text}");
    }
    Ok(())
}

const R1C1_TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/r1c1_observations.tsv"
);

/// The cell that `base` names, such as `D5`, as a position.
fn position(base: &str) -> Result<sheetrs_core::CellPos, Box<dyn StdError>> {
    let cell = sheetrs_core::CellRef::from_a1(base)?;
    Ok(sheetrs_core::CellPos {
        row: cell.row.index,
        col: cell.col.index,
    })
}

#[test]
fn a1_and_r1c1_references_convert_into_each_other() -> Result<(), Box<dyn StdError>> {
    let table = fs::read_to_string(R1C1_TABLE)?;
    let mut differences = Vec::new();
    for line in table.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [base, a1, r1c1, expected_back] = fields.as_slice() else {
            return Err(format!("not a row: {line:?}").into());
        };
        // The oracle reads a name, a sheet or a text that is not a reference in a way that is
        // not the one of a reference.
        if a1.contains('\'') || a1.starts_with('R') {
            continue;
        }
        let base = position(base)?;
        let context = Context::default();
        let expression = parse(a1, Dialect::Ooxml, context)?;
        let written = sheetrs_formula::print_at(&expression, Dialect::Ooxml, Some(base));
        if written != *r1c1 {
            differences.push(format!(
                "to r1c1 {a1:?}: oracle {r1c1:?}, written {written:?}"
            ));
        }
        let back = sheetrs_formula::parse_at(&written, Dialect::Ooxml, context, Some(base))?;
        let again = print(&back, Dialect::Ooxml);
        if again != *expected_back {
            differences.push(format!(
                "back {written:?}: expected {expected_back:?}, written {again:?}"
            ));
        }
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

#[test]
fn sheet_references_convert_between_a1_and_r1c1() -> Result<(), Box<dyn StdError>> {
    let base = position("D5")?;
    let context = Context::default();
    for a1 in ["'Hoja 2'!A1", "S1!$A$1:B2", "S1:S3!C4", "SUM(S1!A:A,1)"] {
        let expression = parse(a1, Dialect::Ooxml, context).map_err(|e| format!("a1 {a1}: {e}"))?;
        let written = sheetrs_formula::print_at(&expression, Dialect::Ooxml, Some(base));
        let back = sheetrs_formula::parse_at(&written, Dialect::Ooxml, context, Some(base))
            .map_err(|e| format!("r1c1 {written}: {e}"))?;
        assert_eq!(
            print(&back, Dialect::Ooxml),
            print(&expression, Dialect::Ooxml),
            "{written}"
        );
    }
    Ok(())
}

#[test]
fn a_r1c1_shift_that_leaves_the_sheet_is_a_name_that_is_not_found() -> Result<(), Box<dyn StdError>>
{
    let base = position("D5")?;
    let context = Context::default();
    for (r1c1, a1) in [
        ("R[-10]C", "r[-10]c"),
        ("R[-5]C", "r[-5]c"),
        ("RC[-4]", "rc[-4]"),
        ("R[1048576]C", "r[1048576]c"),
        ("R0C1", "r0c1"),
        ("R1C[-4]", "r1c[-4]"),
        ("R[-5]C[-1]+1", "r[-5]c[-1]+1"),
        ("SUM(R[-5]C)", "SUM(r[-5]c)"),
    ] {
        let read = sheetrs_formula::parse_at(r1c1, Dialect::Ooxml, context, Some(base))
            .map_err(|e| format!("r1c1 {r1c1}: {e}"))?;
        assert_eq!(print(&read, Dialect::Ooxml), a1, "{r1c1}");
    }
    Ok(())
}
