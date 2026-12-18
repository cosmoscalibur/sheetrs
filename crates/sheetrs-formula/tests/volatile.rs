//! The volatile functions in the two modes. `replicate` reads the system, as the oracle does, and
//! its results are compared with the oracle by what they are (type and range), not by value.
//! `injected` takes the seed, the system values and the location of the document from the
//! workbook, and gives results that are the same every time.

use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{Cell, CellPos, Environment, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

const INPUTS: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/volatile_inputs.txt"
);
const TABLE: &str = concat!(
    env!("CARGO_MANIFEST_DIR"),
    "/../sheetrs-testkit/data/volatile_observations.tsv"
);

fn book() -> Result<Workbook, Box<dyn StdError>> {
    let mut book = Workbook::new();
    let mut sheet = book.sheet_builder("S1");
    sheet.set(
        CellPos { row: 0, col: 0 },
        &Cell {
            value: Value::Number(1.0),
            formula: None,
            stale: false,
        },
    )?;
    sheet.finish();
    Ok(book)
}

fn value_at(book: &Workbook, input: &str, row: u32, col: u32) -> Result<Value, Box<dyn StdError>> {
    let expression = parse(
        input,
        Dialect::Ooxml,
        Context {
            names: &[],
            sheets: None,
        },
    )
    .map_err(|_| format!("not read: {input}"))?;
    let site = Site {
        workbook: book,
        sheet: 0,
        cell: CellPos { row, col },
        now: 46_000.5,
        resolver: None,
    };
    Ok(evaluate(&expression, &site))
}

fn kind(value: &Value) -> &'static str {
    match value {
        Value::Number(_) | Value::Bool(_) | Value::Empty | Value::EmptyResult => "n",
        Value::Text(_) => "s",
        Value::Error(_) => "e",
    }
}

/// The inputs whose value is a text that the machine decides (`LINUX`, `WNT` or `MACOSX`), which are
/// compared by their type.
const BY_TYPE: &[&str] = &[
    "CELL(\"filename\")",
    "CELL(\"filename\",A1)",
    "INFO(\"system\")",
    "INFO(\"osversion\")",
    "INFO(\"release\")",
];

#[test]
fn replicated_volatile_functions_give_the_type_and_the_range_of_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let book = book()?;
    let inputs = fs::read_to_string(INPUTS)?;
    let table = fs::read_to_string(TABLE)?;
    let mut found = Vec::new();
    for (index, (input, line)) in inputs.lines().zip(table.lines()).enumerate() {
        let value = value_at(&book, input, u32::try_from(index)?, 7)?;
        let seen = line.split_once('\t').ok_or("observation")?.1;
        let ok = if BY_TYPE.contains(&input) {
            if input.starts_with("CELL") {
                // A document that is not saved has no location: the oracle's is a text with the
                // location, the engine's holds the sheet and an empty location until it is given
                // one.
                matches!(&value, Value::Text(t) if t.ends_with("'#$S1"))
            } else {
                kind(&value) == "s"
            }
        } else {
            match (&value, seen.split_once(':')) {
                (Value::Number(n), Some(("n", text))) => text.parse::<f64>() == Ok(*n),
                (Value::Bool(flag), Some(("n", text))) => {
                    text.parse::<f64>() == Ok(f64::from(u8::from(*flag)))
                }
                (Value::Text(t), Some(("s", text))) => **t == *text,
                (Value::Error(kind), Some(("e", rest))) => rest
                    .split_once(':')
                    .is_some_and(|(_, e)| e == kind.as_text()),
                _ => false,
            }
        };
        if !ok {
            found.push(format!("{input}: oracle {seen}, calculated {value:?}"));
        }
    }
    assert!(found.is_empty(), "\n{}", found.join("\n"));
    Ok(())
}

/// The workbook that injects the seed `seed`.
fn book_with_seed(seed: u64) -> Result<Workbook, Box<dyn StdError>> {
    let mut book = book()?;
    book.set_environment(Environment {
        seed: Some(seed),
        ..Environment::default()
    });
    Ok(book)
}

/// The number that the formula `input` gives in the cell (`row`, 7) of `book`.
fn number_at(book: &Workbook, input: &str, row: u32) -> Result<f64, Box<dyn StdError>> {
    match value_at(book, input, row, 7)? {
        Value::Number(number) => Ok(number),
        other => Err(format!("{input}: {other:?}").into()),
    }
}

#[test]
fn an_injected_seed_repeats_the_random_result_of_a_cell() -> Result<(), Box<dyn StdError>> {
    let first = book_with_seed(42)?;
    assert_eq!(
        value_at(&first, "RAND()", 0, 7)?,
        value_at(&first, "RAND()", 0, 7)?
    );
    Ok(())
}

#[test]
fn an_injected_seed_gives_another_random_result_in_another_cell() -> Result<(), Box<dyn StdError>> {
    let first = book_with_seed(42)?;
    assert_ne!(
        value_at(&first, "RAND()", 0, 7)?,
        value_at(&first, "RAND()", 1, 7)?
    );
    Ok(())
}

#[test]
fn another_injected_seed_gives_another_random_result() -> Result<(), Box<dyn StdError>> {
    assert_ne!(
        value_at(&book_with_seed(42)?, "RAND()", 0, 7)?,
        value_at(&book_with_seed(43)?, "RAND()", 0, 7)?
    );
    Ok(())
}

/// Two calls in one cell are two numbers.
#[test]
fn two_calls_of_rand_in_one_cell_are_two_numbers() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_at(&book_with_seed(42)?, "RAND()=RAND()", 0, 7)?,
        Value::Bool(false)
    );
    Ok(())
}

/// The same two numbers each time.
#[test]
fn two_calls_of_rand_in_one_cell_are_the_same_two_each_time() -> Result<(), Box<dyn StdError>> {
    let first = book_with_seed(42)?;
    assert_eq!(
        value_at(&first, "RAND()+RAND()", 0, 7)?,
        value_at(&first, "RAND()+RAND()", 0, 7)?
    );
    Ok(())
}

#[test]
fn rand_gives_a_number_from_zero_up_to_one() -> Result<(), Box<dyn StdError>> {
    let first = book_with_seed(42)?;
    for row in 0..200 {
        assert!((0.0..1.0).contains(&number_at(&first, "RAND()", row)?));
    }
    Ok(())
}

#[test]
fn randbetween_gives_a_whole_number_between_its_ends() -> Result<(), Box<dyn StdError>> {
    let first = book_with_seed(42)?;
    for row in 0..200 {
        let whole = number_at(&first, "RANDBETWEEN(3,5)", row)?;
        assert!((3.0..=5.0).contains(&whole) && whole.fract() == 0.0);
    }
    Ok(())
}

#[test]
fn randarray_gives_numbers_between_its_ends() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        value_at(
            &book_with_seed(42)?,
            "SUMPRODUCT(--(_xlfn.RANDARRAY(5,5,10,20,TRUE)>=10))",
            0,
            7
        )?,
        Value::Number(25.0)
    );
    Ok(())
}

/// The workbook that injects the system values of a `LINUX` machine, the directory of the user and a document.
fn book_with_system() -> Result<Workbook, Box<dyn StdError>> {
    let mut book = book()?;
    book.set_environment(Environment {
        system: Some("LINUX".to_owned()),
        os_version: Some("Linux 6.1".to_owned()),
        release: Some("26.8.0".to_owned()),
        directory: Some("/home/user/".to_owned()),
        document_url: Some("file:///work/book.xlsx".to_owned()),
        ..Environment::default()
    });
    Ok(book)
}

fn injected(input: &str) -> Result<Value, Box<dyn StdError>> {
    value_at(&book_with_system()?, input, 0, 7)
}

#[test]
fn the_injected_system_is_what_info_system_gives() -> Result<(), Box<dyn StdError>> {
    assert_eq!(injected("INFO(\"system\")")?, Value::Text("LINUX".into()));
    Ok(())
}

#[test]
fn the_injected_version_is_what_info_osversion_gives() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        injected("INFO(\"osversion\")")?,
        Value::Text("Linux 6.1".into())
    );
    Ok(())
}

#[test]
fn the_injected_release_is_what_info_release_gives() -> Result<(), Box<dyn StdError>> {
    assert_eq!(injected("INFO(\"release\")")?, Value::Text("26.8.0".into()));
    Ok(())
}

#[test]
fn the_injected_directory_is_what_info_directory_gives() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        injected("INFO(\"directory\")")?,
        Value::Text("/home/user/".into())
    );
    Ok(())
}

/// The oracle writes the location of the document between quotes, and the sheet after `#$`.
#[test]
fn the_injected_document_is_what_cell_filename_gives() -> Result<(), Box<dyn StdError>> {
    assert_eq!(
        injected("CELL(\"filename\")")?,
        Value::Text("'file:///work/book.xlsx'#$S1".into())
    );
    Ok(())
}
