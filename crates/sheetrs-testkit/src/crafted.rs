//! Hand-written packages opened by the oracle and by a reader, cell by cell.

use std::collections::BTreeMap;
use std::error::Error as StdError;
use std::fs;
use std::sync::{Mutex, PoisonError};

use sheetrs_core::{CellPos, CellRef, Visibility, Workbook};

use crate::case::{Case, Observed, Op, Read, SheetSpec, TextFilter};
use crate::compare::{Leniency, matches};
use crate::oracle;

/// A package with the range of one sheet to compare.
#[derive(Debug, Clone)]
pub struct Package {
    /// The case name that a difference is reported under.
    pub name: String,
    /// The bytes of the file.
    pub bytes: Vec<u8>,
    /// The sheet to read.
    pub sheet: String,
    /// The range of the sheet to read, such as `A1:B2`.
    pub range: String,
}

/// Serializes the runs against `LibreOffice`: each starts a process that the others would
/// disturb.
static ORACLE: Mutex<()> = Mutex::new(());

/// Opens each package with the oracle and with `read`, and fails with every cell of its sheet
/// where they differ, as far as `leniency` allows them to.
///
/// Files are written to `dir` as `{group}_{index}.{extension}`. A text `filter` is the import
/// filter the oracle opens them with.
///
/// # Errors
///
/// When the packages cannot be written or the oracle cannot run; differences are a panic of
/// the assertion.
///
/// # Panics
///
/// When a package is read differently by the oracle and by `read`.
pub fn assert_reads_as_the_oracle(
    dir: &str,
    group: &str,
    extension: &str,
    filter: Option<&TextFilter>,
    packages: &[Package],
    read: impl Fn(&str) -> Result<Workbook, Box<dyn StdError>>,
    leniency: impl Fn(&crate::case::CellValue, Option<&sheetrs_core::Cell>) -> Leniency,
) -> Result<(), Box<dyn StdError>> {
    let run = Run {
        locale: None,
        dir,
        group,
        extension,
        filter,
    };
    assert_reads_in(&run, packages, read, leniency)
}

/// Where the files of a run are written, how the oracle opens them and in which locale.
pub struct Run<'a> {
    /// The system locale of the oracle for the run, a tag such as `es-CO`; `None` for the one
    /// that has no language of its own.
    pub locale: Option<&'a str>,
    /// The directory of the files.
    pub dir: &'a str,
    /// The name that the files of the run start with.
    pub group: &'a str,
    /// The extension of the files.
    pub extension: &'a str,
    /// The import filter of a text file.
    pub filter: Option<&'a TextFilter>,
}

/// As [`assert_reads_as_the_oracle`], for the run `run`, which can fix the locale of the oracle.
///
/// # Errors
///
/// As [`assert_reads_as_the_oracle`].
///
/// # Panics
///
/// As [`assert_reads_as_the_oracle`].
pub fn assert_reads_in(
    run: &Run<'_>,
    packages: &[Package],
    read: impl Fn(&str) -> Result<Workbook, Box<dyn StdError>>,
    leniency: impl Fn(&crate::case::CellValue, Option<&sheetrs_core::Cell>) -> Leniency,
) -> Result<(), Box<dyn StdError>> {
    let Run {
        locale,
        dir,
        group,
        extension,
        filter,
    } = *run;
    let _guard = ORACLE.lock().unwrap_or_else(PoisonError::into_inner);
    let filter = filter.cloned();
    let path = |index: usize| format!("{dir}/{group}_{index}.{extension}");
    let mut cases = Vec::new();
    for (index, package) in packages.iter().enumerate() {
        fs::write(path(index), &package.bytes)?;
        cases.push(Case {
            name: package.name.clone(),
            sheets: vec![SheetSpec {
                name: "Dummy".to_owned(),
                cells: BTreeMap::new(),
            }],
            ops: vec![Op::Open {
                path: path(index),
                filter: filter.clone(),
            }],
            reads: vec![Read {
                sheet: package.sheet.clone(),
                range: package.range.clone(),
            }],
        });
    }
    let report = oracle::run_in_locale(&cases, locale)?;

    let mut differences = Vec::new();
    for (index, (outcome, package)) in report.results.iter().zip(packages).enumerate() {
        let name = &package.name;
        let ours = read(&path(index));
        let line = match (outcome, &ours) {
            (oracle::Outcome::Observed(observed), Ok(workbook)) => {
                let sheet = workbook.sheet(&package.sheet);
                let mut found = Vec::new();
                // The cells of the range are numbered from its first cell.
                let first = package
                    .range
                    .split(':')
                    .next()
                    .and_then(|corner| CellRef::from_a1(corner).ok())
                    .map_or((0, 0), |cell| (cell.row.index, cell.col.index));
                for (row, cells) in (first.0..).zip(&observed.reads[0].cells) {
                    for (col, expected) in (first.1..).zip(cells) {
                        let actual = sheet.and_then(|sheet| {
                            sheet.get(CellPos { row, col }).map(|view| view.to_cell())
                        });
                        let agrees = match leniency(expected, actual.as_ref()) {
                            Leniency::Mismatch => false,
                            Leniency::FormulaOptional => {
                                matches(expected, actual.as_ref(), true, true)
                            }
                            Leniency::Strict => matches(expected, actual.as_ref(), true, false),
                            Leniency::Values => matches(expected, actual.as_ref(), false, false),
                            Leniency::Kept => {
                                actual.as_ref().is_some_and(|cell| !cell.stale)
                                    && matches(expected, actual.as_ref(), false, false)
                            }
                        };
                        if !agrees {
                            found.push(format!(
                                "{name} at {row},{col}: oracle {expected:?}, read {actual:?}"
                            ));
                        }
                    }
                }
                found.extend(workbook_differences(name, workbook, observed));
                (!found.is_empty()).then(|| found.join("\n"))
            }
            (oracle::Outcome::Observed(observed), Err(error)) => Some(format!(
                "{name}: oracle {:?}, read failed: {error}",
                observed.reads[0].cells.first().and_then(|row| row.first())
            )),
            (oracle::Outcome::Failed { error, .. }, Ok(_)) => {
                Some(format!("{name}: oracle failed ({error}), read succeeded"))
            }
            (oracle::Outcome::Failed { .. }, Err(_)) => None,
        };
        differences.extend(line);
    }
    assert!(differences.is_empty(), "\n{}", differences.join("\n"));
    Ok(())
}

/// Whether the documents the workbook refers to are those the oracle names, each document
/// matching a different name. A path relative to the workbook is the end of the address that the
/// oracle gives it.
fn same_links(workbook: &Workbook, observed: &[String]) -> bool {
    let mut unused: Vec<&String> = observed.iter().collect();
    for link in workbook.external_links() {
        // A path relative to the workbook is named by the oracle with the folder it found the
        // workbook in; the reader does not know that folder.
        let target = link.target.clone();
        let suffix = format!("/{target}");
        let Some(position) = unused
            .iter()
            .position(|name| **name == target || name.ends_with(&suffix))
        else {
            return false;
        };
        unused.remove(position);
    }
    unused.is_empty()
}

/// What differs between the workbook a reader returned and what the oracle observed of the whole
/// workbook: its sheets, the macro modules it holds and the documents it refers to.
fn workbook_differences(name: &str, workbook: &Workbook, observed: &Observed) -> Vec<String> {
    let mut found = Vec::new();
    // The sheets keep their order and names, and a hidden sheet stays hidden.
    let ours: Vec<_> = workbook
        .sheets()
        .map(|sheet| {
            (
                sheet.name().to_owned(),
                sheet.visibility() == Visibility::Visible,
            )
        })
        .collect();
    let theirs: Vec<_> = observed
        .sheets
        .iter()
        .map(|sheet| (sheet.name.clone(), sheet.visible))
        .collect();
    if ours != theirs {
        found.push(format!("{name}: oracle sheets {theirs:?}, read {ours:?}"));
    }
    let mut modules: Vec<(String, String)> = workbook
        .macro_modules()
        .iter()
        .map(|module| (module.library.clone(), module.name.clone()))
        .collect();
    modules.sort();
    if modules != observed.basic_modules {
        found.push(format!(
            "{name}: oracle modules {:?}, read {modules:?}",
            observed.basic_modules
        ));
    }
    let mut names: Vec<(Option<String>, String, bool)> = workbook
        .names()
        .iter()
        .map(|name| {
            let scope = name
                .scope
                .and_then(|index| workbook.sheets().nth(index))
                .map(|sheet| sheet.name().to_owned());
            (scope, name.name.clone(), name.hidden)
        })
        .collect();
    names.sort();
    let mut seen: Vec<_> = observed
        .named_ranges
        .iter()
        .map(|name| (name.scope.clone(), name.name.clone(), name.kind & 16 != 0))
        .collect();
    seen.sort();
    if names != seen {
        found.push(format!("{name}: oracle names {seen:?}, read {names:?}"));
    }
    if !same_links(workbook, &observed.external_links) {
        found.push(format!(
            "{name}: oracle links {:?}, read {:?}",
            observed.external_links,
            workbook.external_links()
        ));
    }
    found
}
