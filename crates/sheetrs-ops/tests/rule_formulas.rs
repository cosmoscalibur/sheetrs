//! The formulas of the validations follow the cells that operations move and the sheets that they
//! rename, and the merged areas, validations and conditional formats follow the inserted and deleted
//! lines.

use sheetrs_formula::Dialect;
use sheetrs_testkit::ops;
use sheetrs_testkit::ops::apply;
use std::error::Error as StdError;
use std::fmt::Write as _;
use std::io::{Cursor, Read as _, Write as _};

use sheetrs_core::{
    CellPos, ConditionalFormat, FormulaGrammar, Table, Validation, ValidationKind, Workbook,
};
use sheetrs_ops::{CellsRef, Clipboard, NameRef, Operation};

/// The first limit of the list validation of `Report` after `operation`, the list being `formula`
/// in the grammar `grammar`.
fn after(
    grammar: FormulaGrammar,
    formula: &str,
    operation: &Operation,
) -> Result<String, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("Data").finish();
    let mut report = workbook.sheet_builder("Report");
    let cell = CellPos { row: 0, col: 0 };
    report.add_validation(Validation {
        first: formula.to_owned(),
        ..Validation::new(vec![(cell, cell)], ValidationKind::List)
    });
    report.finish();
    workbook.set_formula_grammar(grammar);
    apply(&mut workbook, operation)?;
    let report = workbook.sheet("Report").ok_or("no sheet")?;
    let rule = report.validations().first().ok_or("no validation")?;
    Ok(rule.first.clone())
}

#[test]
fn a_list_follows_the_rows_deleted_above_it() -> Result<(), Box<dyn StdError>> {
    let delete = ops::delete_rows("Data", 0..1);
    let found = after(FormulaGrammar::Ooxml, "Data!$B$5:$B$9", &delete)?;
    assert_eq!(found, "Data!$B$4:$B$8");
    Ok(())
}

#[test]
fn a_list_of_ods_follows_the_rows_deleted_above_it() -> Result<(), Box<dyn StdError>> {
    let delete = ops::delete_rows("Data", 0..1);
    let found = after(FormulaGrammar::OpenFormula, "[$Data.$B$5:.$B$9]", &delete)?;
    assert_eq!(found, "[$Data.$B$4:.$B$8]");
    Ok(())
}

#[test]
fn a_list_names_a_renamed_sheet_by_its_new_name() -> Result<(), Box<dyn StdError>> {
    let rename = Operation::RenameSheet {
        sheet: "Data".to_owned(),
        name: "Source".to_owned(),
    };
    let found = after(FormulaGrammar::Ooxml, "Data!$B$5:$B$9", &rename)?;
    assert_eq!(found, "Source!$B$5:$B$9");
    Ok(())
}

const OBSERVED: &str = include_str!("../../sheetrs-testkit/data/rule_formulas_observations.tsv");

/// The first cell and the formula of each validation of `observe_rule_formulas.py` after
/// `operation`, and their base cells.
fn moved(operation: Option<&Operation>) -> Result<(Vec<String>, Vec<CellPos>), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (column, formula) in [(0, "A2>0"), (2, "B1+$E$2+B$2+$E3>0")] {
        let area = (
            CellPos {
                row: 1,
                col: column,
            },
            CellPos {
                row: 9,
                col: column,
            },
        );
        sheet.add_validation(Validation {
            first: formula.to_owned(),
            ..Validation::new(vec![area], ValidationKind::Custom)
        });
    }
    sheet.finish();
    if let Some(operation) = operation {
        apply(&mut workbook, operation)?;
    }
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let formulas = sheet
        .validations()
        .iter()
        .filter_map(|rule| {
            let first = rule.areas.first()?.0;
            let column = char::from(b'A' + u8::try_from(first.col).ok()?);
            Some(format!("{column}{}\t{}", first.row + 1, rule.first))
        })
        .collect();
    Ok((formulas, bases(&workbook)))
}

/// A custom formula over two areas, of which the first by column, then by row, is not the first
/// one, read by the oracle from XLSX and written by it from the first cell of the first area, after
/// the load and after a row is inserted above the second area.
#[test]
fn a_validation_of_several_areas_counts_from_the_first_cell_by_column_as_in_the_oracle()
-> Result<(), Box<dyn StdError>> {
    let context = sheetrs_formula::Context {
        names: &[],
        sheets: None,
    };
    let changes = [
        ("several", None),
        ("several_insert4", Some(ops::insert_rows("S1", 3..4))),
    ];
    for (label, operation) in changes {
        let mut workbook = sheetrs_xlsx::read(several_areas()?)?;
        if let Some(operation) = &operation {
            apply(&mut workbook, operation)?;
        }
        let sheet = workbook.sheet("S1").ok_or("no sheet")?;
        let mut read = Vec::new();
        for rule in sheet.validations() {
            let first = rule.areas.first().ok_or("no area")?.0;
            let formula = sheetrs_formula::parse(&rule.first, Dialect::Ooxml, context)?;
            let moved = sheetrs_formula::shift(
                &formula,
                i64::from(first.row) - i64::from(rule.base.row),
                i64::from(first.col) - i64::from(rule.base.col),
            );
            read.push(sheetrs_formula::print(&moved, Dialect::Ooxml));
        }
        let prefix = format!("{label}\t");
        let observed: Vec<&str> = OBSERVED
            .lines()
            .filter_map(|line| line.strip_prefix(&prefix)?.split_once('\t'))
            .map(|(_, formula)| formula)
            .collect();
        assert_eq!(read, observed, "{label}");
    }
    Ok(())
}

/// The package of `observe_rule_formulas.py` with two validations of two areas.
fn several_areas() -> Result<Cursor<Vec<u8>>, Box<dyn StdError>> {
    let mut package = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for (name, text) in [
        (
            "xl/workbook.xml",
            r#"<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="S1" sheetId="1" r:id="rId1"/></sheets></workbook>"#,
        ),
        (
            "xl/_rels/workbook.xml.rels",
            r#"<Relationships><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>"#,
        ),
        (
            "xl/worksheets/sheet1.xml",
            r#"<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData/><dataValidations count="2"><dataValidation type="custom" sqref="D3:D5 A5:A10"><formula1>A3&gt;0</formula1></dataValidation><dataValidation type="custom" sqref="F3:F5 E5:E10"><formula1>A1&gt;1</formula1></dataValidation></dataValidations></worksheet>"#,
        ),
    ] {
        package.start_file(name, zip::write::SimpleFileOptions::default())?;
        package.write_all(text.as_bytes())?;
    }
    let mut written = package.finish()?;
    written.set_position(0);
    Ok(written)
}

#[test]
fn the_formulas_of_validations_move_as_the_oracle_moves_them() -> Result<(), Box<dyn StdError>> {
    let changes = [
        ("load", None),
        ("row1", Some(ops::delete_rows("S1", 0..1))),
        ("row2", Some(ops::delete_rows("S1", 1..2))),
        ("rows23", Some(ops::delete_rows("S1", 1..3))),
        ("colA", Some(ops::delete_columns("S1", 0..1))),
        ("insert2", Some(ops::insert_rows("S1", 1..2))),
        ("insert5", Some(ops::insert_rows("S1", 4..5))),
    ];
    for (label, operation) in changes {
        let observed: Vec<String> = OBSERVED
            .lines()
            .filter_map(|line| {
                let (areas, formula) = line
                    .strip_prefix(label)?
                    .strip_prefix('\t')?
                    .split_once('\t')?;
                Some(format!("{}\t{formula}", areas.split(':').next()?))
            })
            .collect();
        let (formulas, base_cells) = moved(operation.as_ref())?;
        assert_eq!(formulas, observed, "{label}");
        assert_eq!(base_cells, observed_bases(label)?, "{label}");
    }
    Ok(())
}

/// The cells that the validations of `workbook` count their relative references from, each once.
fn bases(workbook: &Workbook) -> Vec<CellPos> {
    let mut found: Vec<CellPos> = workbook
        .sheets()
        .flat_map(|sheet| sheet.validations())
        .map(|rule| rule.base)
        .collect();
    found.sort();
    found.dedup();
    found
}

/// The cells that the oracle saves in ODS for the same after the change `label`.
fn observed_bases(label: &str) -> Result<Vec<CellPos>, Box<dyn StdError>> {
    let prefix = format!("base_{label}\t");
    let mut found = OBSERVED
        .lines()
        .filter_map(|line| line.strip_prefix(&prefix))
        .map(|cell| Ok(area_of(cell)?.0))
        .collect::<Result<Vec<_>, Box<dyn StdError>>>()?;
    found.sort();
    Ok(found)
}

fn area_of(text: &str) -> Result<(CellPos, CellPos), Box<dyn StdError>> {
    let (first, last) = text.split_once(':').unwrap_or((text, text));
    let pos = |address: &str| -> Result<CellPos, Box<dyn StdError>> {
        let cell = sheetrs_core::CellRef::from_a1(address)?;
        Ok(CellPos {
            row: cell.row.index,
            col: cell.col.index,
        })
    };
    Ok((pos(first)?, pos(last)?))
}

/// The areas and the formula of each validation of a sheet.
type Rules = Vec<(Vec<(CellPos, CellPos)>, String)>;

/// The validations of `observe_rule_formulas.py` for copies and cuts after the copy or cut of
/// `source` to the cell at `to` of the sheet `dest`, and the base cells of all of them.
fn pasted(
    source: &str,
    dest: &str,
    to: (u32, u32),
    cut: bool,
) -> Result<(Rules, Vec<CellPos>), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (area, formula) in [("A2:A5", "B2+$E$2+A3>0"), ("D2:D5", "D2>1")] {
        sheet.add_validation(Validation {
            first: formula.to_owned(),
            ..Validation::new(vec![area_of(area)?], ValidationKind::Custom)
        });
    }
    sheet.finish();
    workbook.sheet_builder("S2").finish();
    let range = |sheet: &str, first, last| CellsRef {
        sheet: sheet.to_owned(),
        first,
        last,
    };
    let (first, last) = area_of(source)?;
    let corner = CellPos {
        row: to.0,
        col: to.1,
    };
    let taken = range("S1", first, last).into();
    let take = if cut {
        Operation::Cut { target: taken }
    } else {
        Operation::Copy { target: taken }
    };
    let paste = Operation::Paste {
        target: range(dest, corner, corner).into(),
    };
    let clipboard = Clipboard::new();
    sheetrs_ops::apply(&mut workbook, &take, sheetrs_ops::Clock::Local, &clipboard)?;
    sheetrs_ops::apply(&mut workbook, &paste, sheetrs_ops::Clock::Local, &clipboard)?;
    let sheet = workbook.sheet(dest).ok_or("no sheet")?;
    let mut rules: Rules = sheet
        .validations()
        .iter()
        .map(|rule| (rule.areas.clone(), rule.first.clone()))
        .collect();
    rules.sort();
    Ok((rules, bases(&workbook)))
}

#[test]
fn validations_travel_with_copies_and_cuts_as_in_the_oracle() -> Result<(), Box<dyn StdError>> {
    let changes = [
        ("copy_free", "A2:A5", "S1", (9, 6), false),
        ("copy_part", "A3:A4", "S1", (0, 6), false),
        ("copy_above", "A2:A5", "S1", (0, 0), false),
        ("copy_over_rule", "A2:A3", "S1", (2, 3), false),
        ("copy_blank_over_rule", "H2:H3", "S1", (2, 3), false),
        ("cut_free", "A2:A5", "S1", (9, 6), true),
        ("cut_part", "A2:A3", "S1", (9, 6), true),
        ("cut_referenced", "E2:E2", "S1", (7, 7), true),
        ("sheet_free", "A3:A4", "S2", (0, 6), false),
        ("sheet_top", "A2:A3", "S2", (0, 0), false),
        ("cut_sheet", "A2:A3", "S2", (9, 6), true),
    ];
    for (label, source, dest, to, cut) in changes {
        let mut observed: Rules = OBSERVED
            .lines()
            .filter_map(|line| line.strip_prefix(label)?.strip_prefix('\t'))
            .map(|line| {
                let (areas, formula) = line.split_once('\t').ok_or("no formula")?;
                let areas = areas
                    .split(' ')
                    .map(area_of)
                    .collect::<Result<Vec<_>, _>>()?;
                Ok::<_, Box<dyn StdError>>((areas, formula.to_owned()))
            })
            .collect::<Result<_, _>>()?;
        observed.sort();
        let (rules, base_cells) = pasted(source, dest, to, cut)?;
        assert_eq!(rules, observed, "{label}");
        assert_eq!(base_cells, observed_bases(label)?, "{label}");
    }
    Ok(())
}

#[test]
fn a_cut_leaves_no_validation_over_the_cells_it_empties() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.add_validation(Validation {
        first: "A2>0".to_owned(),
        ..Validation::new(vec![area_of("A2:A5")?], ValidationKind::Custom)
    });
    sheet.finish();
    let (first, last) = area_of("A2:A3")?;
    let cut = Operation::Cut {
        target: CellsRef {
            sheet: "S1".to_owned(),
            first,
            last,
        }
        .into(),
    };
    sheetrs_ops::apply(
        &mut workbook,
        &cut,
        sheetrs_ops::Clock::Local,
        &Clipboard::new(),
    )?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.validations()[0].areas, [area_of("A4:A5")?]);
    Ok(())
}

#[test]
fn a_copied_validation_reads_the_name_that_its_name_was_renamed_to() -> Result<(), Box<dyn StdError>>
{
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.add_validation(Validation {
        first: "low>0".to_owned(),
        ..Validation::new(vec![area_of("A2")?], ValidationKind::Custom)
    });
    sheet.finish();
    let low = NameRef {
        name: "low".to_owned(),
        sheet: None,
    };
    let clipboard = Clipboard::new();
    let range = |cell| {
        area_of(cell).map(|(first, last)| CellsRef {
            sheet: "S1".to_owned(),
            first,
            last,
        })
    };
    for operation in [
        Operation::AddName {
            target: low.clone(),
            expression: "$S1.$B$1".to_owned(),
        },
        Operation::Copy {
            target: range("A2")?.into(),
        },
        Operation::RenameName {
            target: low.clone(),
            new_name: "floor".to_owned(),
        },
        Operation::Paste {
            target: range("C2")?.into(),
        },
    ] {
        sheetrs_ops::apply(
            &mut workbook,
            &operation,
            sheetrs_ops::Clock::Local,
            &clipboard,
        )?;
    }
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let found = sheet
        .validations()
        .iter()
        .find(|rule| rule.covers(area_of("C2").map_or(CellPos { row: 0, col: 0 }, |a| a.0)))
        .map(|rule| rule.first.as_str());
    assert_eq!(found, Some("floor>0"));
    Ok(())
}

/// The book of `observe_rule_formulas.py` for copies and cuts, as XLSX.
fn package() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (area, formula) in [("A2:A5", "B2+$E$2+A3>0"), ("D2:D5", "D2>1")] {
        sheet.add_validation(Validation {
            first: formula.to_owned(),
            ..Validation::new(vec![area_of(area)?], ValidationKind::Custom)
        });
    }
    // A merged area that starts in the cells that are copied and cut.
    let (first, last) = area_of("A2:B2")?;
    sheet.add_merged_area(first, last);
    sheet.finish();
    workbook.sheet_builder("S2").finish();
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    // The writer gives no conditional formats from the model, so they go in the XML of the sheet:
    // one over the cells, whose formula reads the cell at its side, and two that differ only in the
    // cell that they read from their own.
    let mut formats = String::new();
    for (area, formula) in [("A2:A5", "B2"), ("C3", "A1"), ("E3", "C1")] {
        write!(
            formats,
            r#"<conditionalFormatting sqref="{area}"><cfRule type="cellIs" operator="greaterThan" priority="1"><formula>{formula}</formula></cfRule></conditionalFormatting>"#
        )?;
    }
    let mut source = zip::ZipArchive::new(Cursor::new(written.into_inner()))?;
    let mut target = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..source.len() {
        let mut part = source.by_index(index)?;
        let name = part.name()?.into_owned();
        let mut text = String::new();
        part.read_to_string(&mut text)?;
        if name == "xl/worksheets/sheet1.xml" {
            text = text.replace("<dataValidations", &format!("{formats}<dataValidations"));
        }
        target.start_file(name, zip::write::SimpleFileOptions::default())?;
        target.write_all(text.as_bytes())?;
    }
    let package = target.finish()?.into_inner();
    let workbook = sheetrs_xlsx::read(Cursor::new(package))?;
    assert_eq!(
        workbook
            .sheet("S1")
            .ok_or("no sheet")?
            .conditional_formats()
            .len(),
        3
    );
    Ok(workbook)
}

/// The cells of each validation of each sheet, each with the formula as that cell reads it: a
/// file read again can write the same references from another base cell. With `saved`, as a cell
/// reads it in the file of XLSX that the oracle saves, which keeps the text and counts it from the
/// first cell of the areas by column, then by row.
fn covered(workbook: &Workbook, saved: bool) -> Vec<(String, u32, u32, String)> {
    let context = sheetrs_formula::Context {
        names: &[],
        sheets: None,
    };
    let mut found = Vec::new();
    for sheet in workbook.sheets() {
        for rule in sheet.validations() {
            let anchor = rule.areas.iter().map(|(first, _)| *first);
            let base = anchor
                .min_by_key(|first| (first.col, first.row))
                .filter(|_| saved)
                .unwrap_or(rule.base);
            for (first, last) in &rule.areas {
                for row in first.row..=last.row {
                    for col in first.col..=last.col {
                        let read = sheetrs_formula::parse(&rule.first, Dialect::Ooxml, context)
                            .map_or_else(
                                |_| rule.first.clone(),
                                |expression| {
                                    let moved = sheetrs_formula::shift(
                                        &expression,
                                        i64::from(row) - i64::from(base.row),
                                        i64::from(col) - i64::from(base.col),
                                    );
                                    sheetrs_formula::print(&moved, Dialect::Ooxml)
                                },
                            );
                        found.push((sheet.name().to_owned(), row, col, read));
                    }
                }
            }
        }
    }
    found.sort();
    found
}

#[test]
fn the_package_of_a_paste_holds_the_validations_and_merged_areas_of_the_model()
-> Result<(), Box<dyn StdError>> {
    let changes = [
        ("A2:A5", "S1", "G10", false),
        ("A3:A4", "S1", "G1", false),
        ("A2:A5", "S1", "A1", false),
        ("A2:A3", "S1", "D3", false),
        ("A2:A3", "S2", "A1", false),
        ("A2:A3", "S1", "G1:G9", false),
        ("A2:A5", "S1", "G10", true),
        ("A2:A3", "S1", "G10", true),
        ("A2:A3", "S2", "G10", true),
        // The merged area would pass the last column.
        ("A2", "S1", "XFD20", false),
        // The formula of the format leaves the sheet, and is like no other.
        ("C3", "S1", "A1", false),
    ];
    for (source, dest, to, cut) in changes {
        let mut workbook = package()?;
        let range = |sheet: &str, cells| {
            area_of(cells).map(|(first, last)| CellsRef {
                sheet: sheet.to_owned(),
                first,
                last,
            })
        };
        let taken = range("S1", source)?.into();
        let take = if cut {
            Operation::Cut { target: taken }
        } else {
            Operation::Copy { target: taken }
        };
        let paste = Operation::Paste {
            target: range(dest, to)?.into(),
        };
        let clipboard = Clipboard::new();
        sheetrs_ops::apply(&mut workbook, &take, sheetrs_ops::Clock::Local, &clipboard)?;
        sheetrs_ops::apply(&mut workbook, &paste, sheetrs_ops::Clock::Local, &clipboard)?;
        let (corner, _) = area_of(to)?;
        let pasted = workbook.sheet(dest).ok_or("no sheet")?;
        assert_ne!(formatted(&workbook).len(), 0, "{source} to {dest}!{to}");
        assert!(
            source == "C3" || pasted.validations().iter().any(|rule| rule.covers(corner)),
            "{source} to {dest}!{to} carries nothing"
        );
        let mut written = Cursor::new(Vec::new());
        sheetrs_xlsx::write(&workbook, &mut written)?;
        let read = sheetrs_xlsx::read(Cursor::new(written.into_inner()))?;
        assert_eq!(
            covered(&workbook, true),
            covered(&read, false),
            "{source} to {dest}!{to}, cut {cut}"
        );
        assert_eq!(
            formatted(&workbook),
            formatted(&read),
            "{source} to {dest}!{to}, cut {cut}"
        );
        assert_eq!(
            merges(&workbook),
            merges(&read),
            "{source} to {dest}!{to}, cut {cut}"
        );
    }
    Ok(())
}

#[test]
fn a_cut_pasted_after_a_change_carries_the_formats_to_the_cells_it_moved()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = package()?;
    let range = |cells| {
        area_of(cells).map(|(first, last)| CellsRef {
            sheet: "S1".to_owned(),
            first,
            last,
        })
    };
    let clipboard = Clipboard::new();
    let cut = Operation::Cut {
        target: range("A2:B5")?.into(),
    };
    sheetrs_ops::apply(&mut workbook, &cut, sheetrs_ops::Clock::Local, &clipboard)?;
    let change = Operation::AddName {
        target: NameRef {
            name: "added".to_owned(),
            sheet: None,
        },
        expression: "1".to_owned(),
    };
    sheetrs_ops::apply(
        &mut workbook,
        &change,
        sheetrs_ops::Clock::Local,
        &clipboard,
    )?;
    let paste = Operation::Paste {
        target: range("G10")?.into(),
    };
    sheetrs_ops::apply(&mut workbook, &paste, sheetrs_ops::Clock::Local, &clipboard)?;
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let read = sheetrs_xlsx::read(Cursor::new(written.into_inner()))?;
    assert_eq!(formatted(&workbook), formatted(&read));
    Ok(())
}

#[test]
fn a_cut_pasted_after_a_change_leaves_the_validations_that_read_it() -> Result<(), Box<dyn StdError>>
{
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    for (area, formula) in [("A2:A3", "A2>0"), ("D2", "$A$2>0")] {
        sheet.add_validation(Validation {
            first: formula.to_owned(),
            ..Validation::new(vec![area_of(area)?], ValidationKind::Custom)
        });
    }
    sheet.finish();
    let range = |cells| {
        area_of(cells).map(|(first, last)| CellsRef {
            sheet: "S1".to_owned(),
            first,
            last,
        })
    };
    let clipboard = Clipboard::new();
    let cut = Operation::Cut {
        target: range("A2:A3")?.into(),
    };
    sheetrs_ops::apply(&mut workbook, &cut, sheetrs_ops::Clock::Local, &clipboard)?;
    workbook.add_sheet("Later", 1);
    let paste = Operation::Paste {
        target: range("G10")?.into(),
    };
    sheetrs_ops::apply(&mut workbook, &paste, sheetrs_ops::Clock::Local, &clipboard)?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let found = sheet
        .validations()
        .iter()
        .find(|rule| rule.covers(CellPos { row: 1, col: 3 }))
        .map(|rule| rule.first.as_str());
    assert_eq!(found, Some("$A$2>0"));
    Ok(())
}

#[test]
fn a_paste_from_another_workbook_takes_the_validations_it_covers() -> Result<(), Box<dyn StdError>>
{
    let mut source = Workbook::new();
    source.sheet_builder("S1").finish();
    let mut target = Workbook::new();
    let mut sheet = target.sheet_builder("S1");
    sheet.add_validation(Validation {
        first: "A2>0".to_owned(),
        ..Validation::new(vec![area_of("A2:A3")?], ValidationKind::Custom)
    });
    sheet.finish();
    let cell = |cells| {
        area_of(cells).map(|(first, last)| CellsRef {
            sheet: "S1".to_owned(),
            first,
            last,
        })
    };
    let clipboard = Clipboard::new();
    let copy = Operation::Copy {
        target: cell("C1")?.into(),
    };
    sheetrs_ops::apply(&mut source, &copy, sheetrs_ops::Clock::Local, &clipboard)?;
    let paste = Operation::Paste {
        target: cell("A2")?.into(),
    };
    sheetrs_ops::apply(&mut target, &paste, sheetrs_ops::Clock::Local, &clipboard)?;
    let sheet = target.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.validations()[0].areas, [area_of("A3")?]);
    Ok(())
}

/// The merged areas of each sheet, in the order of their cells.
fn merges(workbook: &Workbook) -> Vec<(String, u32, u32, u32, u32)> {
    let mut found: Vec<_> = workbook
        .sheets()
        .flat_map(|sheet| {
            let name = sheet.name().to_owned();
            sheet
                .merged_areas()
                .iter()
                .map(move |(first, last)| (name.clone(), first.row, first.col, last.row, last.col))
        })
        .collect();
    found.sort();
    found
}

/// Each cell that a conditional format covers, with the formula of its first condition and the cell
/// it is written from.
fn formatted(workbook: &Workbook) -> Vec<(String, u32, u32, u32, u32, String)> {
    let mut found = Vec::new();
    for sheet in workbook.sheets() {
        for format in sheet.conditional_formats() {
            let row = format
                .areas
                .iter()
                .map(|area| area.0.row)
                .min()
                .unwrap_or(0);
            let col = format
                .areas
                .iter()
                .map(|area| area.0.col)
                .min()
                .unwrap_or(0);
            let Some(sheetrs_core::ConditionalEntry::Condition { first, .. }) =
                format.entries.first()
            else {
                continue;
            };
            for (from, to) in &format.areas {
                for at_row in from.row..=to.row {
                    for at_col in from.col..=to.col {
                        let name = sheet.name().to_owned();
                        found.push((name, at_row, at_col, row, col, first.clone()));
                    }
                }
            }
        }
    }
    found.sort();
    found
}

/// `workbook` written and read as XLSX, with `tail` at the end of the XML of its first sheet.
fn with_tail(workbook: &Workbook, tail: &str) -> Result<Workbook, Box<dyn StdError>> {
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(workbook, &mut written)?;
    let mut source = zip::ZipArchive::new(Cursor::new(written.into_inner()))?;
    let mut target = zip::ZipWriter::new(Cursor::new(Vec::new()));
    for index in 0..source.len() {
        let mut part = source.by_index(index)?;
        let name = part.name()?.into_owned();
        let mut text = String::new();
        part.read_to_string(&mut text)?;
        if name == "xl/worksheets/sheet1.xml" {
            text = text.replace("</worksheet>", &format!("{tail}</worksheet>"));
        }
        target.start_file(name, zip::write::SimpleFileOptions::default())?;
        target.write_all(text.as_bytes())?;
    }
    Ok(sheetrs_xlsx::read(Cursor::new(
        target.finish()?.into_inner(),
    ))?)
}

/// A sheet with a list of `B3:B5` over `G1:G3` in the form for lists of another sheet, which the
/// writer does not give.
fn extension_list() -> Result<Workbook, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.add_merged_area(CellPos { row: 0, col: 4 }, CellPos { row: 0, col: 5 });
    sheet.finish();
    with_tail(
        &workbook,
        concat!(
            r#"<extLst><ext uri="{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">"#,
            r#"<x14:dataValidations count="1" xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">"#,
            r#"<x14:dataValidation type="list" allowBlank="1"><x14:formula1><xm:f>S1!$G$1:$G$3</xm:f></x14:formula1>"#,
            r#"<xm:sqref>B3:B5</xm:sqref></x14:dataValidation></x14:dataValidations></ext></extLst>"#
        ),
    )
}

/// The areas and the list of the validations of `S1` after `workbook` is written and read.
fn lists(workbook: &Workbook) -> Result<Rules, Box<dyn StdError>> {
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(workbook, &mut written)?;
    let read = sheetrs_xlsx::read(Cursor::new(written.into_inner()))?;
    let sheet = read.sheet("S1").ok_or("no sheet")?;
    Ok(sheet
        .validations()
        .iter()
        .map(|rule| (rule.areas.clone(), rule.first.clone()))
        .collect())
}

#[test]
fn a_validation_of_the_extension_moves_with_its_cells() -> Result<(), Box<dyn StdError>> {
    let mut workbook = extension_list()?;
    apply(&mut workbook, &ops::delete_rows("S1", 1..2))?;
    let expected = vec![(vec![area_of("B2:B4")?], "$G$1:$G$2".to_owned())];
    let found: Rules = lists(&workbook)?
        .into_iter()
        .map(|(areas, list)| (areas, list.replace("'S1'!", "").replace("S1!", "")))
        .collect();
    assert_eq!(found, expected);
    Ok(())
}

#[test]
fn a_validation_of_the_extension_is_pasted_and_followed() -> Result<(), Box<dyn StdError>> {
    let range = |cells| -> Result<CellsRef, Box<dyn StdError>> {
        let (first, last) = area_of(cells)?;
        Ok(CellsRef {
            sheet: "S1".to_owned(),
            first,
            last,
        })
    };
    // What is copied or cut, where it goes and the validation that the package then holds.
    let cases = [
        ("B3:B5", "D3", false, vec!["B3:B5", "D3:D5"], "$G$1:$G$3"),
        ("B3:B5", "D3", true, vec!["D3:D5"], "$G$1:$G$3"),
        ("G1:G3", "I1", true, vec!["B3:B5"], "$I$1:$I$3"),
    ];
    for (source, to, cut, areas, list) in cases {
        let mut workbook = extension_list()?;
        let clipboard = Clipboard::new();
        let target = range(source)?.into();
        let take = if cut {
            Operation::Cut { target }
        } else {
            Operation::Copy { target }
        };
        sheetrs_ops::apply(&mut workbook, &take, sheetrs_ops::Clock::Local, &clipboard)?;
        let paste = Operation::Paste {
            target: range(to)?.into(),
        };
        sheetrs_ops::apply(&mut workbook, &paste, sheetrs_ops::Clock::Local, &clipboard)?;
        let mut covered = Vec::new();
        for (held, formula) in lists(&workbook)? {
            assert_eq!(
                formula.replace("'S1'!", "").replace("S1!", ""),
                list,
                "{source} to {to}"
            );
            covered.extend(held);
        }
        covered.sort();
        let expected = areas
            .into_iter()
            .map(area_of)
            .collect::<Result<Vec<_>, _>>()?;
        assert_eq!(covered, expected, "{source} to {to}, cut {cut}");
    }
    Ok(())
}

#[test]
fn a_deleted_column_of_a_table_is_renamed_in_the_rules_of_a_package()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.add_table(Table {
        name: "Table1".to_owned(),
        area: area_of("A1:B3")?,
        header: true,
        totals: false,
        columns: vec!["A".to_owned(), "B".to_owned()],
    });
    sheet.finish();
    let rule = Validation {
        first: "SUM(Table1[A])>0".to_owned(),
        ..Validation::new(vec![area_of("E5")?], ValidationKind::Custom)
    };
    workbook.set_validations(0, vec![rule])?;
    // Read back, so that the validation is in the XML of a package.
    let format = concat!(
        r#"<conditionalFormatting sqref="E7"><cfRule type="expression" priority="1">"#,
        "<formula>SUM(Table1[A])&gt;1</formula></cfRule></conditionalFormatting>"
    );
    let mut workbook = with_tail(&workbook, format)?;
    apply(&mut workbook, &ops::delete_columns("S1", 0..1))?;
    let rules = lists(&workbook)?;
    let formulas: Vec<_> = rules.iter().map(|(_, formula)| formula.as_str()).collect();
    assert_eq!(formulas, ["SUM(Table1[B])>0"]);
    let found = workbook.sheet("S1").ok_or("no sheet")?;
    let conditions: Vec<_> = found
        .conditional_formats()
        .iter()
        .flat_map(|format| format.entries.iter())
        .collect();
    assert!(
        format!("{conditions:?}").contains("SUM(Table1[B])>1"),
        "{conditions:?}"
    );
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let mut package = zip::ZipArchive::new(Cursor::new(written.into_inner()))?;
    let mut xml = String::new();
    package
        .by_name("xl/worksheets/sheet1.xml")?
        .read_to_string(&mut xml)?;
    assert!(xml.contains("SUM(Table1[B])&gt;1"), "{xml}");
    Ok(())
}

#[test]
fn renaming_a_name_is_followed_by_the_validations_and_conditional_formats_of_a_package()
-> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    workbook.sheet_builder("S1").finish();
    let target = sheetrs_ops::NameRef {
        name: "rate".to_owned(),
        sheet: None,
    };
    let add = Operation::AddName {
        target: target.clone(),
        expression: "S1!$A$1".to_owned(),
    };
    apply(&mut workbook, &add)?;
    let tail = concat!(
        r#"<conditionalFormatting sqref="B1"><cfRule type="expression" priority="1">"#,
        "<formula>rate&gt;1</formula></cfRule><cfRule type=\"colorScale\" priority=\"2\"><colorScale>",
        r#"<cfvo type="formula" val="rate+1"/><cfvo type="max"/><color rgb="FFFF0000"/>"#,
        r#"<color rgb="FF00FF00"/></colorScale></cfRule></conditionalFormatting>"#,
        r#"<dataValidations count="1"><dataValidation type="custom" sqref="B1">"#,
        "<formula1>rate&gt;1</formula1></dataValidation></dataValidations>"
    );
    let mut workbook = with_tail(&workbook, tail)?;
    let rename = Operation::RenameName {
        target,
        new_name: "factor".to_owned(),
    };
    apply(&mut workbook, &rename)?;
    let found = workbook.sheet("S1").ok_or("no sheet")?;
    let formulas: Vec<_> = found
        .validations()
        .iter()
        .map(|validation| validation.first.clone())
        .collect();
    assert_eq!(formulas, ["factor>1"]);
    let mut written = Cursor::new(Vec::new());
    sheetrs_xlsx::write(&workbook, &mut written)?;
    let mut package = zip::ZipArchive::new(Cursor::new(written.into_inner()))?;
    let mut xml = String::new();
    package
        .by_name("xl/worksheets/sheet1.xml")?
        .read_to_string(&mut xml)?;
    assert!(xml.contains("<formula>factor&gt;1</formula>"), "{xml}");
    assert!(xml.contains("<formula1>factor&gt;1</formula1>"), "{xml}");
    assert!(xml.contains(r#"val="factor+1""#), "{xml}");
    Ok(())
}

const FRAME_LINES: &str = include_str!("../../sheetrs-testkit/data/frame_lines_observations.tsv");

/// The merged area, the validation and the conditional format of the sheet of
/// `observe_frame_lines.py` after `operation`, each as the range that holds it.
fn frame_after(operation: &Operation) -> Result<[String; 3], Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    let (first, last) = area_of("B2:C4")?;
    sheet.add_merged_area(first, last);
    sheet.add_validation(Validation::new(
        vec![area_of("B5:D8")?],
        ValidationKind::Custom,
    ));
    sheet.add_conditional_format(ConditionalFormat {
        areas: vec![area_of("B12:C14")?],
        entries: Vec::new(),
    });
    sheet.finish();
    apply(&mut workbook, operation)?;
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    let text = |area: Option<&(CellPos, CellPos)>| {
        area.map_or_else(String::new, |(first, last)| {
            let cell = |pos: &CellPos| {
                let column = char::from(b'A' + u8::try_from(pos.col).unwrap_or(0));
                format!("{column}{}", pos.row + 1)
            };
            format!("{}:{}", cell(first), cell(last))
        })
    };
    Ok([
        text(sheet.merged_areas().first()),
        text(
            sheet
                .validations()
                .first()
                .and_then(|rule| rule.areas.first()),
        ),
        text(
            sheet
                .conditional_formats()
                .first()
                .and_then(|format| format.areas.first()),
        ),
    ])
}

#[test]
fn inserted_and_deleted_lines_move_the_areas_of_a_sheet_as_the_oracle_moves_them()
-> Result<(), Box<dyn StdError>> {
    for line in FRAME_LINES.lines() {
        let fields: Vec<&str> = line.split('\t').collect();
        let [
            label,
            operation,
            first,
            count,
            merged,
            validated,
            conditional,
        ] = fields[..]
        else {
            return Err(format!("unreadable observation: {line}").into());
        };
        let (first, count): (u32, u32) = (first.parse()?, count.parse()?);
        let operation = match operation {
            "insert_rows" => ops::insert_rows("S1", first..first + count),
            "insert_columns" => ops::insert_columns("S1", first..first + count),
            "delete_rows" => ops::delete_rows("S1", first..first + count),
            "delete_columns" => ops::delete_columns("S1", first..first + count),
            other => return Err(format!("unknown operation: {other}").into()),
        };
        assert_eq!(
            frame_after(&operation)?,
            [merged, validated, conditional],
            "{label}"
        );
    }
    Ok(())
}

/// The formulas of the validations of `S1` after a validation that reads `low` is copied to `C2`
/// and, with `rename` between the two, pasted there.
fn validations_copied_around(rename: &str) -> Result<Vec<String>, Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.add_validation(Validation {
        first: "low>0".to_owned(),
        ..Validation::new(vec![area_of("A2")?], ValidationKind::Custom)
    });
    sheet.finish();
    let low = NameRef {
        name: "low".to_owned(),
        sheet: None,
    };
    let clipboard = Clipboard::new();
    let range = |cell| {
        area_of(cell).map(|(first, last)| CellsRef {
            sheet: "S1".to_owned(),
            first,
            last,
        })
    };
    for operation in [
        Operation::AddName {
            target: low.clone(),
            expression: "$S1.$B$1".to_owned(),
        },
        Operation::Copy {
            target: range("A2")?.into(),
        },
        Operation::RenameName {
            target: low.clone(),
            new_name: rename.to_owned(),
        },
        Operation::Paste {
            target: range("C2")?.into(),
        },
    ] {
        sheetrs_ops::apply(
            &mut workbook,
            &operation,
            sheetrs_ops::Clock::Local,
            &clipboard,
        )?;
    }
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    Ok(sheet
        .validations()
        .iter()
        .map(|validation| validation.first.clone())
        .collect())
}

#[test]
fn a_copied_validation_reads_a_name_renamed_to_one_it_cannot_hold_as_it_is_exported()
-> Result<(), Box<dyn StdError>> {
    // One validation covers the cells that were copied and the pasted one.
    assert_eq!(validations_copied_around("a b")?, ["a_b>0"]);
    Ok(())
}

#[test]
fn a_validation_that_read_a_replaced_name_reads_no_name() -> Result<(), Box<dyn StdError>> {
    let mut workbook = Workbook::new();
    let mut sheet = workbook.sheet_builder("S1");
    sheet.add_validation(Validation {
        first: "taken>0".to_owned(),
        ..Validation::new(vec![area_of("A2")?], ValidationKind::Custom)
    });
    sheet.finish();
    let name = |name: &str| NameRef {
        name: name.to_owned(),
        sheet: None,
    };
    for operation in [
        Operation::AddName {
            target: name("old"),
            expression: "$S1.$B$1".to_owned(),
        },
        Operation::AddName {
            target: name("taken"),
            expression: "$S1.$C$1".to_owned(),
        },
        Operation::RenameName {
            target: name("old"),
            new_name: "taken".to_owned(),
        },
    ] {
        apply(&mut workbook, &operation)?;
    }
    let sheet = workbook.sheet("S1").ok_or("no sheet")?;
    assert_eq!(sheet.validations()[0].first, "#NAME?>0");
    Ok(())
}
