//! Compares the engine with the output of `observe_config.py` for the same data and inputs:
//! `probe <data> <inputs> <oracle output>` prints each input with the oracle's observation, the
//! engine's, and the distance in units of the last place of the numbers.

use std::fs;

use sheetrs_core::{Cell, CellPos, DateSystem, Settings, Value, Workbook};
use sheetrs_formula::{Context, Dialect, Site, evaluate, parse};

fn column(letters: &str) -> u32 {
    letters
        .bytes()
        .fold(0, |n, b| n * 26 + u32::from(b - b'A' + 1))
        - 1
}

fn ulps(a: f64, b: f64) -> i128 {
    let key = |x: f64| {
        let bits = i128::from(i64::from_ne_bytes(x.to_bits().to_ne_bytes()));
        if bits < 0 {
            i128::from(i64::MIN) - bits
        } else {
            bits
        }
    };
    key(a) - key(b)
}

fn main() -> Result<(), Box<dyn std::error::Error>> {
    let mut arguments = std::env::args().skip(1);
    let (Some(data), Some(inputs), Some(oracle)) =
        (arguments.next(), arguments.next(), arguments.next())
    else {
        return Err("usage: probe <data> <inputs> <oracle output>".into());
    };
    let mut book = Workbook::new();
    let mut sheet = book.sheet_builder("S1");
    for line in fs::read_to_string(data)?.lines().filter(|l| !l.is_empty()) {
        let (address, content) = line.split_once('\t').ok_or("cell line")?;
        let letters: String = address
            .chars()
            .take_while(char::is_ascii_alphabetic)
            .collect();
        let row: u32 = address[letters.len()..].parse()?;
        let value = match content.split_once(':') {
            Some(("s", text)) => Value::Text(text.into()),
            Some(("e", text)) => Value::Error(sheetrs_core::ErrorKind::from_text(text)),
            Some((_, number)) => Value::Number(number.parse()?),
            None => return Err("kind".into()),
        };
        sheet.set(
            CellPos {
                row: row - 1,
                col: column(&letters),
            },
            &Cell {
                value,
                formula: None,
                stale: false,
            },
        )?;
    }
    sheet.finish();
    book.set_settings(Settings::xlsx_absent());
    book.set_date_system(DateSystem::Date1900);
    let inputs = fs::read_to_string(inputs)?;
    let observed = fs::read_to_string(oracle)?;
    let mut seen = observed.lines();
    for (index, input) in inputs.lines().filter(|l| !l.trim().is_empty()).enumerate() {
        let theirs = seen
            .next()
            .and_then(|line| line.splitn(3, '\t').nth(2))
            .unwrap_or("?")
            .to_owned();
        let Ok(expression) = parse(
            input,
            Dialect::Ooxml,
            Context {
                names: &[],
                sheets: None,
            },
        ) else {
            println!("UNRD\t{input}\t{theirs}\t\t");
            continue;
        };
        let site = Site {
            workbook: &book,
            sheet: 0,
            cell: CellPos {
                row: u32::try_from(index)?,
                col: 7,
            },
            now: 46_349.5,
            resolver: None,
        };
        let value = evaluate(&expression, &site);
        let ours = match &value {
            Value::Number(n) => format!("n:{n:?}"),
            Value::Bool(b) => format!("n:{:?}", f64::from(u8::from(*b))),
            Value::Text(t) => format!("s:{t}"),
            Value::Error(kind) => format!("e:{}", kind.as_text()),
            other => format!("{other:?}"),
        };
        let note = match (&value, theirs.strip_prefix("n:")) {
            (Value::Number(n), Some(o)) => o
                .parse::<f64>()
                .map(|o| format!("{} ulp", ulps(*n, o)))
                .unwrap_or_default(),
            _ => String::new(),
        };
        let theirs = match theirs
            .strip_prefix("e:")
            .and_then(|rest| rest.split_once(':'))
        {
            Some((_, text)) => format!("e:{text}"),
            None => theirs,
        };
        let same = theirs == ours || (note == "0 ulp");
        println!(
            "{}\t{input}\t{theirs}\t{ours}\t{note}",
            if same { "ok  " } else { "DIFF" }
        );
    }
    Ok(())
}
