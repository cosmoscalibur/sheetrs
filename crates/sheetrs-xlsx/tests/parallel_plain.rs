//! A worksheet that is read in blocks gives what a read in one piece gives, also when something in
//! a block depends on what came before it.
//!
//! Each case repeats the odd element every 500 rows of a part of several megabytes, so that it is
//! at the cut of some block whichever way the blocks fall.

use std::collections::BTreeMap;
use std::error::Error as StdError;
use std::io::{Cursor, Read, Write};
use std::sync::{Mutex, PoisonError};

use sheetrs_xlsx::{read, read_parallel, worksheets_read_in_blocks};
use zip::write::{SimpleFileOptions, ZipWriter};

const MAIN: &str = "http://schemas.openxmlformats.org/spreadsheetml/2006/main";

fn row(n: u32) -> String {
    format!(
        r#"<row r="{n}"><c r="A{n}"><v>{n}</v></c><c r="B{n}" t="inlineStr"><is><t>t{n}</t></is></c></row>"#
    )
}

/// The bytes that the first block holds, which the cut is counted from.
const BLOCK: usize = 1 << 20;

/// Rows 1 to 26 000 (2.5 MiB) with `odd(n)` in place of the rows that `at` picks.
fn rows(odd: &dyn Fn(u32) -> String, at: &dyn Fn(u32) -> bool) -> String {
    (1..=26_000)
        .map(|n| if at(n) { odd(n) } else { row(n) })
        .collect()
}

/// Rows up to the first cut with `odd` placed so that the byte `inner` of it, where an inner `<row`
/// or the like starts, is the last row start before the end of the first block, and the rows that
/// fill the part after it. `head` is what comes before the rows in the part.
fn rows_cut_at(head: &str, odd: &str, inner: usize) -> String {
    let mut text = String::new();
    let mut n = 1;
    // Stop before the position where `odd` has to start, and fill the rest with spaces.
    let start = BLOCK - 8 - inner;
    while head.len() + text.len() + row(n).len() < start {
        text.push_str(&row(n));
        n += 1;
    }
    text.push_str(&" ".repeat(start - head.len() - text.len()));
    text.push_str(odd);
    text.extend((n + 1..n + 16_000).map(row));
    text
}

/// A package whose only part has `root` before `inner` and the end of the worksheet after it.
fn part_package(root: &str, inner: &str) -> Result<Vec<u8>, Box<dyn StdError>> {
    const REL_NS: &str = "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
    let parts = [
        ("[Content_Types].xml", "<Types/>".to_owned()),
        ("_rels/.rels", "<Relationships/>".to_owned()),
        (
            "xl/workbook.xml",
            format!(
                r#"<workbook xmlns="{MAIN}" xmlns:r="{REL_NS}"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#
            ),
        ),
        (
            "xl/_rels/workbook.xml.rels",
            format!(
                r#"<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="{REL_NS}/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#
            ),
        ),
        (
            "xl/worksheets/sheet1.xml",
            format!("{root}{inner}</worksheet>"),
        ),
    ];
    let mut writer = ZipWriter::new(Cursor::new(Vec::new()));
    let options = SimpleFileOptions::default();
    for (name, content) in parts {
        writer.start_file(name, options)?;
        writer.write_all(content.as_bytes())?;
    }
    Ok(writer.finish()?.into_inner())
}

/// What a read gave: that it failed, or its cells and the entries that writing it gives.
#[derive(Debug, PartialEq)]
enum Outcome {
    Failed,
    Read {
        cells: Vec<String>,
        written: Option<BTreeMap<String, Vec<u8>>>,
    },
}

fn outcome(workbook: Result<sheetrs_core::Workbook, sheetrs_xlsx::Error>) -> Outcome {
    let Ok(workbook) = workbook else {
        return Outcome::Failed;
    };
    let cells = workbook
        .sheets()
        .flat_map(|sheet| {
            sheet
                .cells()
                .map(|(pos, cell)| format!("{}:{}:{:?}", pos.row, pos.col, cell.to_cell()))
                .collect::<Vec<_>>()
        })
        .collect();
    let mut bytes = Cursor::new(Vec::new());
    let written = sheetrs_xlsx::write(&workbook, &mut bytes)
        .ok()
        .and_then(|()| {
            let mut archive = zip::ZipArchive::new(Cursor::new(bytes.into_inner())).ok()?;
            let mut entries = BTreeMap::new();
            for index in 0..archive.len() {
                let mut file = archive.by_index(index).ok()?;
                let mut data = Vec::new();
                file.read_to_end(&mut data).ok()?;
                entries.insert(file.name().ok()?.into_owned(), data);
            }
            Some(entries)
        });
    Outcome::Read { cells, written }
}

/// Serializes the reads in blocks of the tests of this file, which count them in the same process.
static COUNTING: Mutex<()> = Mutex::new(());

/// Reads `package` in one piece and in blocks: what each gave, and how many worksheets the read in
/// blocks read in blocks, a worksheet that it had to read in one piece not being counted.
fn same(package: &[u8]) -> (Outcome, Outcome, usize) {
    let single = outcome(read(Cursor::new(package.to_vec())));
    let _counting = COUNTING.lock().unwrap_or_else(PoisonError::into_inner);
    let before = worksheets_read_in_blocks();
    let blocks = outcome(read_parallel(Cursor::new(package.to_vec()), 2));
    (single, blocks, worksheets_read_in_blocks() - before)
}

type Case = (String, String, String);

/// Checks that each case, as (name, what precedes the rows, the rows), reads the same in one piece
/// and in blocks, and that only the case `plain`, without anything odd in it, is read in blocks:
/// each of the others is one that the reader has to read in one piece.
fn assert_same(cases: Vec<Case>) -> Result<(), Box<dyn StdError>> {
    for (name, root, inner) in cases {
        let (single, blocks, in_blocks) =
            same(&part_package(&root, &format!("{inner}</sheetData>"))?);
        assert_eq!(single, blocks, "{name}");
        assert_eq!(
            in_blocks,
            usize::from(name == "plain" && !cfg!(target_family = "wasm")),
            "{name}"
        );
    }
    Ok(())
}

#[test]
fn names_read_in_blocks_are_read_as_one_piece() -> Result<(), Box<dyn StdError>> {
    let plain = format!(r#"<worksheet xmlns="{MAIN}"><sheetData>"#);
    let prefixed_root = format!(r#"<worksheet xmlns="{MAIN}" xmlns:x="urn:other"><sheetData>"#);
    let every_500 = |n: u32| n.is_multiple_of(500);
    let mut cases: Vec<(String, String, String)> =
        vec![("plain".to_owned(), plain.clone(), rows(&row, &every_500))];
    for (name, root, odd) in [
        (
            "prefixed_child_declared_in_root",
            prefixed_root.clone(),
            (|n| format!(r#"<row r="{n}"><c r="A{n}"><v>1</v><x:ext><v>9</v></x:ext></c></row>"#))
                as fn(u32) -> String,
        ),
        ("prefixed_inline_text", prefixed_root.clone(), |n| {
            format!(
                r#"<row r="{n}"><c r="A{n}" t="inlineStr"><is><x:t>a</x:t><t>b</t></is></c></row>"#
            )
        }),
        ("namespace_redeclared_on_row", plain.clone(), |n| {
            format!(r#"<row r="{n}" xmlns="urn:other"><c r="A{n}"><v>1</v></c></row>"#)
        }),
    ] {
        cases.push((name.to_owned(), root, rows(&odd, &every_500)));
    }
    cases.push((
        "foreign_root".to_owned(),
        r#"<worksheet xmlns="urn:other"><sheetData>"#.to_owned(),
        rows(&row, &every_500),
    ));
    assert_same(cases)
}

#[test]
fn errors_read_in_blocks_are_read_as_one_piece() -> Result<(), Box<dyn StdError>> {
    let plain = format!(r#"<worksheet xmlns="{MAIN}"><sheetData>"#);
    let in_first_block = |n: u32| n == 500;
    let after_first_block = |n: u32| n.is_multiple_of(5000) && n > 13_000;
    let mut cases: Vec<Case> = Vec::new();
    // The errors, in the first block alone (the rows after it are plain) and after it.
    for (name, odd) in [
        (
            "forbidden_character",
            (|n| {
                format!(
                    "<row r=\"{n}\"><c r=\"A{n}\" t=\"inlineStr\"><is><t>a\u{b}b</t></is></c></row>"
                )
            }) as fn(u32) -> String,
        ),
        ("unknown_entity", |n| {
            format!(r#"<row r="{n}"><c r="A{n}" t="str"><v>a&foo;b</v></c></row>"#)
        }),
        ("crossed_end_tag", |n| {
            format!(r#"<row r="{n}"><c r="A{n}"><v>1</v></row></c>"#)
        }),
        ("repeated_attribute", |n| {
            format!(r#"<row r="{n}"><c r="A{n}" r="B{n}"><v>1</v></c></row>"#)
        }),
    ] {
        cases.push((
            format!("{name}_in_first_block"),
            plain.clone(),
            rows(&odd, &in_first_block),
        ));
        cases.push((
            format!("{name}_after_first_block"),
            plain.clone(),
            rows(&odd, &after_first_block),
        ));
    }
    assert_same(cases)
}

#[test]
fn a_part_cut_in_blocks_is_read_as_one_piece() -> Result<(), Box<dyn StdError>> {
    let plain = format!(r#"<worksheet xmlns="{MAIN}"><sheetData>"#);
    let mut cases: Vec<Case> = Vec::new();
    // What the cut of the first block splits: a row that starts where the cut falls.
    let head = plain.as_str();
    let nested = r#"<row r="9"><c r="A9"><v>1</v></c>"#;
    for (name, odd, inner) in [
        (
            "row_without_place_at_cut",
            r#"<row r="-1"><c/><c/><c/><c/><c><v>5</v></c></row>"#.to_owned(),
            0,
        ),
        (
            "nested_row_at_cut",
            format!(r#"{nested}<row r="900001"><c r="A900001"><v>2</v></c></row></row>"#),
            nested.len(),
        ),
        (
            "nested_row_closed_with_space_at_cut",
            format!(r#"{nested}<row r="900001"><c r="A900001"><v>2</v></c></row ></row >"#),
            nested.len(),
        ),
        (
            "comment_with_row_at_cut",
            r#"<row r="9"><c r="A9"><v>1</v></c></row><!-- <row r="1"> -->"#.to_owned(),
            r#"<row r="9"><c r="A9"><v>1</v></c></row><!-- "#.len(),
        ),
        (
            "cdata_with_row_at_cut",
            r#"<row r="9"><c r="A9" t="str"><v><![CDATA[<row r="1">]]></v></c></row>"#.to_owned(),
            r#"<row r="9"><c r="A9" t="str"><v><![CDATA["#.len(),
        ),
    ] {
        cases.push((
            name.to_owned(),
            plain.clone(),
            rows_cut_at(head, &odd, inner),
        ));
    }
    assert_same(cases)
}

/// The cases whose `sheetData` ends early or is opened again, as (name, what precedes the rows, the
/// rows).
fn ends_of_the_data() -> Vec<(&'static str, String, String)> {
    let plain = format!(r#"<worksheet xmlns="{MAIN}"><sheetData>"#);
    // `sheetData` ends and only rows follow, which are not inside it; and a second one starts.
    let early_end = format!(
        "{}</sheetData>{}",
        (1..=13_000).map(row).collect::<String>(),
        (13_001..=26_000).map(row).collect::<String>()
    );
    let reopened = format!(
        "{}</sheetData><sheetData>{}</sheetData>",
        (1..=13_000).map(row).collect::<String>(),
        (13_001..=26_000).map(row).collect::<String>()
    );
    vec![
        (
            "sheet_data_closed_only_rows_follow",
            plain.clone(),
            early_end,
        ),
        ("sheet_data_reopened", plain, reopened),
    ]
}

#[test]
fn the_end_of_the_data_in_blocks_is_read_as_the_single_piece_reads_it()
-> Result<(), Box<dyn StdError>> {
    for (name, plain, inner) in ends_of_the_data() {
        let (single, blocks, _) = same(&part_package(&plain, &inner)?);
        assert_eq!(single, blocks, "{name}");
    }
    Ok(())
}

#[test]
fn the_end_of_the_data_in_blocks_is_read_as_one_piece() -> Result<(), Box<dyn StdError>> {
    for (name, plain, inner) in ends_of_the_data() {
        let (_, _, in_blocks) = same(&part_package(&plain, &inner)?);
        assert_eq!(in_blocks, 0, "{name} is read in one piece");
    }
    Ok(())
}
