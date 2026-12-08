//! What the tests of the settings, of the locales and of the lookups share: the cells of a data
//! file of the oracle and the exact comparison with what it observed.

use std::error::Error as StdError;
use std::fs;

use sheetrs_core::{Cell, CellPos, Value, Workbook};

/// Whether a value is the one the oracle observed, to the bit, a boolean being a number there.
pub fn same_bits(value: &Value, observed: &str) -> bool {
    match (value, observed.split_once(':')) {
        (Value::Number(n), Some(("n", text))) => text
            .parse::<f64>()
            .is_ok_and(|o| o.to_bits() == n.to_bits()),
        (Value::Bool(flag), Some(("n", text))) => {
            text.parse::<f64>() == Ok(f64::from(u8::from(*flag)))
        }
        (Value::Text(t), Some(("s", text))) => **t == text.replace("\\n", "\n"),
        (Value::Error(kind), Some(("e", rest))) => rest
            .split_once(':')
            .is_some_and(|(_, e)| e == kind.as_text()),
        _ => false,
    }
}

/// The workbook with the cells of a data file of the oracle (`A1<TAB>n:1` or `s:text`), on the
/// sheet `S1`.
pub fn data_workbook(path: &str) -> Result<Workbook, Box<dyn StdError>> {
    let mut book = Workbook::new();
    let mut sheet = book.sheet_builder("S1");
    for line in fs::read_to_string(path)?.lines().filter(|l| !l.is_empty()) {
        let (address, content) = line.split_once('\t').ok_or("cell line")?;
        let letters: String = address
            .chars()
            .take_while(char::is_ascii_alphabetic)
            .collect();
        let row: u32 = address[letters.len()..].parse()?;
        let value = match content.split_once(':') {
            Some(("s", text)) => Value::Text(text.into()),
            Some((_, number)) => Value::Number(number.parse()?),
            None => return Err("kind".into()),
        };
        let col = letters
            .bytes()
            .fold(0, |n, b| n * 26 + u32::from(b - b'A' + 1))
            - 1;
        sheet.set(
            CellPos { row: row - 1, col },
            &Cell {
                value,
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    Ok(book)
}
