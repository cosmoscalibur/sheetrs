//! Defining and deleting names.

use std::cell::Cell;
use std::convert::Infallible;

use sheetrs_core::{CellPos, CellRef, NamedExpression, Workbook, is_same_name, uppercase_name};
use sheetrs_formula::ast::{Expr, Kind};
use sheetrs_formula::{
    Context, Dialect, find_name, map_leaves, parse_as_loaded, parse_name, parse_name_as_loaded,
    print, resolve,
};

use crate::rewrite::{Change, rewrite_formulas};
use crate::texts::{Reader, body, dialect, rewrite_rules, rewritten};
use crate::{Clipboard, Error, NameFault, NameRef, clipboard, frame};

/// Defines the name that `target` points at as `expression`, in the grammar of the workbook;
/// the formulas that read the name, or any other defined name, are calculated again, and no
/// other.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when the sheet that scopes the name is not there,
/// [`Error::InvalidName`] when the name is not one `LibreOffice` accepts and
/// [`Error::NameExists`] when the scope already has the name, without regard to case.
pub(crate) fn add_name(
    workbook: &mut Workbook,
    target: &NameRef,
    expression: &str,
) -> Result<(), Error> {
    let scope = scope_of(workbook, target)?;
    if let Some(fault) = name_fault(&target.name) {
        return Err(Error::InvalidName {
            name: target.name.clone(),
            fault,
        });
    }
    if workbook
        .names()
        .iter()
        .any(|other| other.scope == scope && is_same_name(&other.name, &target.name))
    {
        return Err(Error::NameExists(target.name.clone()));
    }
    let texts: Vec<String> = workbook
        .names()
        .iter()
        .map(|name| name.name.clone())
        .collect();
    let name_refs: Vec<&str> = texts.iter().map(String::as_str).collect();
    let readers = formulas_that_read_names(workbook, &name_refs, &uppercase_name(&target.name));
    workbook.define_name(NamedExpression {
        name: target.name.clone(),
        scope,
        expression: expression.to_owned(),
        base: sheetrs_core::CellPos { row: 0, col: 0 },
        hidden: false,
    });
    for (sheet, pos) in readers {
        workbook.mark_formula_stale(sheet, pos)?;
    }
    Ok(())
}

/// What keeps `LibreOffice` from accepting `name`, which has to be letters, digits, `_` and `?`,
/// not start with an ASCII digit or `?`, not be a cell reference in A1 and not start with one in
/// R1C1 ([`starts_with_r1c1`]); `None` when it accepts it.
fn name_fault(name: &str) -> Option<NameFault> {
    let Some(first) = name.chars().next() else {
        return Some(NameFault::Empty);
    };
    if first.is_ascii_digit() || first == '?' {
        return Some(NameFault::Start(first));
    }
    if let Some(found) = name
        .chars()
        .find(|c| !(c.is_alphanumeric() || *c == '_' || *c == '?'))
    {
        return Some(NameFault::Character(found));
    }
    let reads_as_reference = CellRef::from_a1(name).is_ok() || starts_with_r1c1(name);
    reads_as_reference.then_some(NameFault::ReadsAsReference)
}

/// Whether `name` starts with a reference of R1C1 that `LibreOffice` refuses in a name: an `R`
/// with the number of a row and then, when a `C` follows, the number of a column or none, or a
/// `C` with the number of a column, whatever follows them (`R1x`, `RC2_`, `R1C`); the letters
/// alone (`R`, `C`, `RC`) only as the whole name. A number out of the sheet, zero among them,
/// makes it no reference (`R0C1`, `R1C16385`).
fn starts_with_r1c1(name: &str) -> bool {
    /// The digits at the start of `text`, as a number when it is from 1 to `last`, and the rest.
    fn number(text: &str, last: u32) -> (Option<bool>, &str) {
        let end = text
            .find(|c: char| !c.is_ascii_digit())
            .unwrap_or(text.len());
        if end == 0 {
            return (None, text);
        }
        let valid = text[..end]
            .parse::<u32>()
            .is_ok_and(|value| (1..=last).contains(&value));
        (Some(valid), &text[end..])
    }
    let mut rest = name;
    let mut numbers = Vec::new();
    let mut letters = false;
    if let Some(after) = rest.strip_prefix(['r', 'R']) {
        letters = true;
        let (row, after) = number(after, sheetrs_core::MAX_ROWS);
        numbers.extend(row);
        rest = after;
    }
    if let Some(after) = rest.strip_prefix(['c', 'C']) {
        letters = true;
        let (column, after) = number(after, sheetrs_core::MAX_COLS);
        numbers.extend(column);
        rest = after;
    }
    if numbers.is_empty() {
        letters && rest.is_empty()
    } else {
        numbers.iter().all(|valid| *valid)
    }
}

/// The sheet and the corners, in order, of the range that the name `target` points at, which is
/// the name of exactly that scope: a name of a sheet is not looked for in the workbook, nor the
/// other way round. The reference may be to another sheet than the one that scopes the name; one
/// that does not name a sheet is in the first sheet, and a run of sheets stands for its first
/// sheet.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when the sheet that scopes the name is not there,
/// [`Error::NoSuchName`] when the scope has no such name and [`Error::NotARange`] when the name
/// stands for anything but one reference to cells that are in the workbook.
pub(crate) fn rectangle_of(
    workbook: &Workbook,
    target: &NameRef,
) -> Result<(String, CellPos, CellPos), Error> {
    let scope = scope_of(workbook, target)?;
    let defined = workbook
        .names()
        .iter()
        .find(|other| other.scope == scope && is_same_name(&other.name, &target.name))
        .ok_or_else(|| Error::NoSuchName(target.name.clone()))?;
    let not_a_range = || Error::NotARange(target.name.clone());
    let texts: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let parsed = parse_name(
        &defined.expression,
        dialect(workbook),
        Context {
            names: &texts,
            sheets: Some(&sheets),
        },
    )
    .map_err(|_| not_a_range())?;
    let Kind::Reference(reference) = parsed.kind else {
        return Err(not_a_range());
    };
    let found = resolve(&reference, &sheets, 0).ok_or_else(not_a_range)?;
    let sheet = sheets.get(found.sheets.0).ok_or_else(not_a_range)?;
    Ok((
        (*sheet).to_owned(),
        CellPos {
            row: found.rows.0,
            col: found.columns.0,
        },
        CellPos {
            row: found.rows.1,
            col: found.columns.1,
        },
    ))
}

fn scope_of(workbook: &Workbook, target: &NameRef) -> Result<Option<usize>, Error> {
    match &target.sheet {
        Some(sheet) => workbook
            .find_sheet_position(sheet)
            .map(Some)
            .ok_or_else(|| Error::NoSuchSheet(sheet.clone())),
        None => Ok(None),
    }
}

/// Removes the name that `target` points at; the formulas that use it read it as a name that is
/// not defined. The formulas that read any defined name are calculated again, and no other.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when the sheet that scopes the name is not there and
/// [`Error::NoSuchName`] when the scope has no such name.
pub(crate) fn delete_name(
    workbook: &mut Workbook,
    clipboard: &Clipboard,
    target: &NameRef,
) -> Result<(), Error> {
    let scope = scope_of(workbook, target)?;
    let texts: Vec<String> = workbook
        .names()
        .iter()
        .map(|name| name.name.clone())
        .collect();
    let name_refs: Vec<&str> = texts.iter().map(String::as_str).collect();
    let readers = formulas_that_read_names(workbook, &name_refs, &uppercase_name(&target.name));
    if !workbook.remove_name(&target.name, scope) {
        return Err(Error::NoSuchName(target.name.clone()));
    }
    clipboard::after_name_deletion(workbook, clipboard, &target.name, scope);
    lower_unresolved(workbook, &target.name)?;
    for (sheet, pos) in readers {
        workbook.mark_formula_stale(sheet, pos)?;
    }
    Ok(())
}

/// Writes in lower case the name `name` in the formulas that no longer resolve it, as the oracle
/// writes a name that is not defined. A name that another scope still defines stays as it was.
fn lower_unresolved(workbook: &mut Workbook, name: &str) -> Result<(), Error> {
    if workbook
        .names()
        .iter()
        .any(|other| is_same_name(&other.name, name))
    {
        return Ok(());
    }
    let texts: Vec<String> = workbook
        .names()
        .iter()
        .map(|defined| defined.name.clone())
        .collect();
    let name_refs: Vec<&str> = texts.iter().map(String::as_str).collect();
    let sheet_names: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    let sheet_refs: Vec<&str> = sheet_names.iter().map(String::as_str).collect();
    let mention = uppercase_name(name);
    rewrite_formulas(
        workbook,
        Context {
            names: &name_refs,
            sheets: Some(&sheet_refs),
        },
        &|text| uppercase_name(text).contains(&mention),
        &|expression, stale| {
            let lowered = map_leaves(expression, &mut |leaf| {
                Ok::<_, Infallible>(match leaf {
                    Kind::Name {
                        text,
                        defined: false,
                    } if is_same_name(text, name) && *text != text.to_lowercase() => {
                        Some(Kind::Name {
                            text: text.to_lowercase(),
                            defined: false,
                        })
                    }
                    _ => None,
                })
            })
            .ok()?;
            (lowered != *expression).then_some(Change {
                expression: lowered,
                stale,
            })
        },
    )
}

/// Gives the name that `target` points at the name `new_name`. The expressions of the names that
/// read it name it as `new_name`; the formulas of the cells keep their text, so a formula that
/// read the name reads whatever its sheet now means by the old one, a name that is not defined
/// giving `#NAME?`. The formulas that read any defined name are calculated again.
///
/// A name reads another as the oracle binds it: the expression of a name of a sheet reads the
/// names of that sheet before those of the workbook, and the expression of a name of the workbook
/// reads as if it were in the first sheet.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when the sheet that scopes the name is not there,
/// [`Error::NoSuchName`] when the scope has no such name, [`Error::InvalidName`] when `new_name`
/// is not one `LibreOffice` accepts and [`Error::NameExists`] when the scope has another name
/// called that, without regard to case; the workbook does not change.
pub(crate) fn rename_name(
    workbook: &mut Workbook,
    clipboard: &Clipboard,
    target: &NameRef,
    new_name: &str,
) -> Result<(), Error> {
    let scope = scope_of(workbook, target)?;
    let pending = clipboard::pending_cut(workbook, clipboard);
    let position = workbook
        .names()
        .iter()
        .position(|other| other.scope == scope && is_same_name(&other.name, &target.name))
        .ok_or_else(|| Error::NoSuchName(target.name.clone()))?;
    if let Some(fault) = name_fault(new_name) {
        return Err(Error::InvalidName {
            name: new_name.to_owned(),
            fault,
        });
    }
    if workbook.names().iter().enumerate().any(|(other, name)| {
        other != position && name.scope == scope && is_same_name(&name.name, new_name)
    }) {
        return Err(Error::NameExists(new_name.to_owned()));
    }
    let dialect = dialect(workbook);
    let texts: Vec<String> = workbook
        .names()
        .iter()
        .map(|name| name.name.clone())
        .collect();
    let name_refs: Vec<&str> = texts.iter().map(String::as_str).collect();
    let defined: Vec<(&str, Option<usize>)> = workbook
        .names()
        .iter()
        .map(|name| (name.name.as_str(), name.scope))
        .collect();
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &name_refs,
        sheets: Some(&sheets),
    };
    let renamed: Vec<NamedExpression> = workbook
        .names()
        .iter()
        .filter_map(|owner| {
            let parsed = parse_name_as_loaded(&owner.expression, dialect, context).ok()?;
            let Ok(expression) = map_leaves(&parsed, &mut |leaf| {
                Ok::<_, Infallible>(match leaf {
                    Kind::Name { text, .. }
                        if find_name(text, owner.scope.unwrap_or(0), &defined)
                            == Some(position) =>
                    {
                        Some(Kind::Name {
                            text: new_name.to_owned(),
                            defined: true,
                        })
                    }
                    _ => None,
                })
            });
            (expression != parsed).then(|| NamedExpression {
                expression: print(&expression, dialect),
                ..owner.clone()
            })
        })
        .collect();
    let readers = formulas_that_read_names(workbook, &name_refs, &uppercase_name(new_name));
    rules_follow_name(workbook, position, new_name)?;
    for owner in renamed {
        workbook.set_name_expression(owner.scope, &owner.name, &owner.expression);
    }
    workbook.rename_name(scope, &target.name, new_name);
    clipboard::after_name_rename(
        workbook,
        clipboard,
        pending,
        (&target.name, new_name),
        scope,
    );
    for (sheet, pos) in readers {
        workbook.mark_formula_stale(sheet, pos)?;
    }
    Ok(())
}

/// Writes `new_name` where the validations and conditional formats, those of the model and those
/// of the XML around the cells of an XLSX package, read the name at `position`; unlike the formulas
/// of the cells, the office has them follow it. A sheet reads its names before those of the
/// workbook.
fn rules_follow_name(
    workbook: &mut Workbook,
    position: usize,
    new_name: &str,
) -> Result<(), Error> {
    let defined: Vec<(String, Option<usize>)> = workbook
        .names()
        .iter()
        .map(|name| (name.name.clone(), name.scope))
        .collect();
    let defined: Vec<(&str, Option<usize>)> = defined
        .iter()
        .map(|(name, scope)| (name.as_str(), *scope))
        .collect();
    let names: Vec<&str> = defined.iter().map(|(name, _)| *name).collect();
    let sheets: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    let sheets: Vec<&str> = sheets.iter().map(String::as_str).collect();
    let context = Context {
        names: &names,
        sheets: Some(&sheets),
    };
    let followed = |expression: &Expr, sheet: usize| {
        let Ok(after) = map_leaves(expression, &mut |leaf| {
            Ok::<_, Infallible>(match leaf {
                Kind::Name { text, .. } if find_name(text, sheet, &defined) == Some(position) => {
                    Some(Kind::Name {
                        text: new_name.to_owned(),
                        defined: true,
                    })
                }
                _ => None,
            })
        });
        after
    };
    rewrite_rules(workbook, context, &followed)?;
    for at in 0..sheets.len() {
        let rewrite = |formula: &str| {
            rewritten(formula, Dialect::Ooxml, context, &|read| followed(read, at))
                .unwrap_or_else(|| formula.to_owned())
        };
        workbook.edit_sheet_opaque(at, |opaque| {
            for part in [&mut opaque.frame.head, &mut opaque.frame.tail] {
                let text = String::from_utf8_lossy(part).into_owned();
                let written = frame::rewrite_formulas(&text, &rewrite);
                let written = frame::rewrite_tagged(&written, "xm:f", &rewrite);
                if written != text {
                    *part = written.into_bytes();
                }
            }
        })?;
    }
    Ok(())
}

/// The cells whose formula reads a defined name, or a name that is not defined and reads as
/// `new_folded`, which the renamed name now answers to. Their text is not read again or changed.
fn formulas_that_read_names(
    workbook: &Workbook,
    names: &[&str],
    new_folded: &str,
) -> Vec<(usize, CellPos)> {
    let dialect = dialect(workbook);
    let folded_names: Vec<String> = names.iter().map(|name| uppercase_name(name)).collect();
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names,
        sheets: Some(&sheets),
    };
    let mut found = Vec::new();
    for (index, view) in workbook.sheets().enumerate() {
        let mut reader = Reader::new(dialect, context);
        for (pos, cell) in view.cells_by_column() {
            let Some(formula) = cell.formula else {
                continue;
            };
            let Some((text, _)) = reader.text(&view, pos, formula) else {
                continue;
            };
            let folded = uppercase_name(&text);
            if !folded_names.iter().any(|name| folded.contains(name))
                && !folded.contains(new_folded)
            {
                continue;
            }
            let reads = Cell::new(false);
            let parsed = body(dialect, &text)
                .and_then(|source| parse_as_loaded(source, dialect, context).ok());
            if let Some(expression) = parsed {
                let Ok(_) = map_leaves(&expression, &mut |leaf| {
                    if let Kind::Name { text, defined } = leaf
                        && (*defined || uppercase_name(text) == new_folded)
                    {
                        reads.set(true);
                    }
                    Ok::<_, Infallible>(None)
                });
            }
            if reads.get() {
                found.push((index, pos));
            }
        }
    }
    found
}
