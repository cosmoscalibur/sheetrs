//! In XLSX, the formulas that read a shared formula whose first cell caches a text or an error that
//! is not trusted are calculated again on load.

use std::collections::BTreeMap;
use std::io::Cursor;

use sheetrs_calc::{Clock, Options, recalculate};
use sheetrs_core::{CellPos, ValueRef};
use sheetrs_testkit::case::{Case, CellValue, Op, Read, SheetSpec};
use sheetrs_testkit::oracle;
use sheetrs_testkit::stale::{Book, Content, package};

type TestResult = Result<(), Box<dyn std::error::Error>>;

const DIR: &str = env!("CARGO_TARGET_TMPDIR");

/// What a reader of the shared cell and a reader of that reader show: the wrong caches, or the
/// results.
const KEPT: [f64; 2] = [999.0, 999.0];
const CALCULATED: [f64; 2] = [60.0, 61.0];

const EXCEL: Option<&str> = Some("Microsoft Excel");

/// A program that saved the package, the attributes and children of the first cell and of the
/// other cell of the shared formula over `H5:H6`, and what a reader of `H6` and a reader of that
/// reader show.
type Group = (
    &'static str,
    Option<&'static str>,
    (&'static str, &'static str),
    (&'static str, &'static str),
    [f64; 2],
);

const TEXT: &str = r#" t="str""#;
const OTHER: &str = r#"<f t="shared" si="0"/><v>y</v>"#;

const GROUPS: [Group; 7] = [
    (
        "text",
        EXCEL,
        (TEXT, r#"<f t="shared" ref="H5:H6" si="0">"x"</f><v>y</v>"#),
        (TEXT, OTHER),
        KEPT,
    ),
    (
        "text_of_no_program",
        None,
        (TEXT, r#"<f t="shared" ref="H5:H6" si="0">"x"</f><v>y</v>"#),
        (TEXT, OTHER),
        CALCULATED,
    ),
    (
        "empty_text",
        EXCEL,
        (TEXT, r#"<f t="shared" ref="H5:H6" si="0">"x"</f><v></v>"#),
        (TEXT, OTHER),
        CALCULATED,
    ),
    (
        "error",
        EXCEL,
        (
            r#" t="e""#,
            r#"<f t="shared" ref="H5:H6" si="0">"x"</f><v>#N/A</v>"#,
        ),
        (TEXT, OTHER),
        CALCULATED,
    ),
    (
        "nothing",
        EXCEL,
        ("", r#"<f t="shared" ref="H5:H6" si="0">"x"</f>"#),
        (TEXT, OTHER),
        CALCULATED,
    ),
    (
        "number",
        EXCEL,
        ("", r#"<f t="shared" ref="H5:H6" si="0">"x"</f><v>7</v>"#),
        (TEXT, r#"<f t="shared" si="0"/><v></v>"#),
        KEPT,
    ),
    (
        "other_cell_empty",
        EXCEL,
        (TEXT, r#"<f t="shared" ref="H5:H6" si="0">"x"</f><v>y</v>"#),
        (TEXT, r#"<f t="shared" si="0"/><v></v>"#),
        KEPT,
    ),
];

fn book(
    generator: Option<&str>,
    first: (&str, &str),
    other: (&str, &str),
) -> Result<Vec<u8>, Box<dyn std::error::Error>> {
    let element = |attributes, children| Content::Element {
        attributes,
        children,
    };
    let cells = [
        // The number keeps the zero-cache rule out of the case.
        ("A1", element("", "<f>2+3</f><v>5</v>")),
        ("D1", element("", "<f>COUNTA(H6)+59</f><v>999</v>")),
        ("E1", element("", "<f>D1+1</f><v>999</v>")),
        ("H5", element(first.0, first.1)),
        ("H6", element(other.0, other.1)),
    ];
    package(&Book {
        generator,
        sheets: &[("S1", &cells)],
        names: &[],
    })
}

#[test]
fn readers_of_a_shared_text_are_calculated_again_on_load() -> TestResult {
    for (name, generator, first, other, expected) in GROUPS {
        let bytes = book(generator, first, other)?;
        let mut workbook = sheetrs_xlsx::read(Cursor::new(bytes))?;
        recalculate(
            &mut workbook,
            Options {
                now: Clock::Fixed(45_000.0),
                all: false,
            },
        )?;
        let sheet = workbook.sheets().next().ok_or("no sheet")?;
        let shown: Vec<f64> = [3, 4]
            .into_iter()
            .filter_map(|col| match sheet.get(CellPos { row: 0, col })?.value {
                ValueRef::Number(number) => Some(number),
                _ => None,
            })
            .collect();
        assert_eq!(shown, expected, "{name}");
    }
    Ok(())
}

/// A part of more than the 2 MiB from which it is read in blocks, whose group and readers are in
/// different blocks.
#[test]
fn shared_groups_keep_their_readers_due_across_blocks() -> TestResult {
    const ROWS: u32 = 60_000;
    let children: Vec<(String, String)> = (1..=ROWS)
        .map(|row| {
            let formula = if row == 1 {
                format!(r#"<f t="shared" ref="H1:H{ROWS}" si="0">"x"</f><v></v>"#)
            } else {
                r#"<f t="shared" si="0"/><v>y</v>"#.to_owned()
            };
            (format!("H{row}"), formula)
        })
        .collect();
    let reader = format!("<f>COUNTA(H{ROWS})+59</f><v>999</v>");
    let mut cells = vec![(
        "D1",
        Content::Element {
            attributes: "",
            children: reader.as_str(),
        },
    )];
    cells.extend(children.iter().map(|(address, formula)| {
        (
            address.as_str(),
            Content::Element {
                attributes: TEXT,
                children: formula.as_str(),
            },
        )
    }));
    let bytes = package(&Book {
        generator: EXCEL,
        sheets: &[("S1", &cells)],
        names: &[],
    })?;
    let mut workbook = sheetrs_xlsx::read_parallel(Cursor::new(bytes), 4)?;
    recalculate(
        &mut workbook,
        Options {
            now: Clock::Fixed(45_000.0),
            all: false,
        },
    )?;
    let sheet = workbook.sheets().next().ok_or("no sheet")?;
    let shown = sheet.get(CellPos { row: 0, col: 3 }).map(|cell| cell.value);
    assert_eq!(shown, Some(ValueRef::Number(60.0)));
    Ok(())
}

#[test]
#[ignore = "needs LibreOffice 26.8 and the Python UNO bridge"]
fn the_oracle_calculates_again_the_readers_of_a_shared_text() -> TestResult {
    let mut cases = Vec::new();
    for (name, generator, first, other, _) in GROUPS {
        let path = format!("{DIR}/shared_readers_{name}.xlsx");
        std::fs::write(&path, book(generator, first, other)?)?;
        cases.push(Case {
            name: name.to_owned(),
            sheets: vec![SheetSpec {
                name: "Dummy".to_owned(),
                cells: BTreeMap::new(),
            }],
            ops: vec![Op::Open { path, filter: None }],
            reads: vec![Read {
                sheet: "S1".to_owned(),
                range: "D1:E1".to_owned(),
            }],
        });
    }
    let observed = oracle::run(&cases)?.into_observed()?;
    for ((name, .., expected), case) in GROUPS.iter().zip(observed) {
        let shown: Vec<f64> = case.reads[0].cells[0]
            .iter()
            .filter_map(|cell| match cell {
                CellValue::Number { v, .. } => Some(*v),
                _ => None,
            })
            .collect();
        assert_eq!(shown, *expected, "{name}");
    }
    Ok(())
}
