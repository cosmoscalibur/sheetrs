//! Defining and deleting names.

use std::cell::Cell;
use std::convert::Infallible;

use sheetrs_core::{CellPos, CellRef, NamedExpression, Workbook};
use sheetrs_formula::ast::Kind;
use sheetrs_formula::{Context, find_name, map_leaves, parse, parse_name, print};

use crate::texts::{Reader, body, dialect};
use crate::{Error, NameRef};

/// Defines the name that `target` points at as `expression`, in the grammar of the workbook;
/// the formulas that used the name before it was defined are calculated again.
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
    if !is_valid(&target.name) {
        return Err(Error::InvalidName(target.name.clone()));
    }
    let lowered = target.name.to_lowercase();
    if workbook
        .names()
        .iter()
        .any(|other| other.scope == scope && other.name.to_lowercase() == lowered)
    {
        return Err(Error::NameExists(target.name.clone()));
    }
    workbook.define_name(NamedExpression {
        name: target.name.clone(),
        scope,
        expression: expression.to_owned(),
        hidden: false,
    });
    // Every formula may have used the name before it was defined.
    workbook.mark_formulas_stale();
    Ok(())
}

/// Whether `LibreOffice` accepts `name`: letters, digits, `_` and `?`, not starting with an ASCII
/// digit and not reading as a cell reference in A1 or R1C1.
fn is_valid(name: &str) -> bool {
    let mut chars = name.chars();
    let Some(first) = chars.next() else {
        return false;
    };
    let base = CellPos { row: 0, col: 0 };
    !first.is_ascii_digit()
        && name
            .chars()
            .all(|c| c.is_alphanumeric() || c == '_' || c == '?')
        && !matches!(name.to_ascii_lowercase().as_str(), "r" | "c")
        && CellRef::from_a1(name).is_err()
        && CellRef::from_r1c1(name, base).is_err()
}

fn scope_of(workbook: &Workbook, target: &NameRef) -> Result<Option<usize>, Error> {
    match &target.sheet {
        Some(sheet) => workbook
            .sheets()
            .position(|view| view.name() == sheet)
            .map(Some)
            .ok_or_else(|| Error::NoSuchSheet(sheet.clone())),
        None => Ok(None),
    }
}

/// Removes the name that `target` points at; the formulas that use it are calculated again and
/// read it as a name that is not defined.
///
/// # Errors
///
/// [`Error::NoSuchSheet`] when the sheet that scopes the name is not there and
/// [`Error::NoSuchName`] when the scope has no such name.
pub(crate) fn delete_name(workbook: &mut Workbook, target: &NameRef) -> Result<(), Error> {
    let scope = scope_of(workbook, target)?;
    if !workbook.remove_name(&target.name, scope) {
        return Err(Error::NoSuchName(target.name.clone()));
    }
    // Every formula may use the name.
    workbook.mark_formulas_stale();
    Ok(())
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
    target: &NameRef,
    new_name: &str,
) -> Result<(), Error> {
    let scope = scope_of(workbook, target)?;
    let lowered = target.name.to_lowercase();
    let position = workbook
        .names()
        .iter()
        .position(|other| other.scope == scope && other.name.to_lowercase() == lowered)
        .ok_or_else(|| Error::NoSuchName(target.name.clone()))?;
    if !is_valid(new_name) {
        return Err(Error::InvalidName(new_name.to_owned()));
    }
    let new_lowered = new_name.to_lowercase();
    if workbook.names().iter().enumerate().any(|(other, name)| {
        other != position && name.scope == scope && name.name.to_lowercase() == new_lowered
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
    let renamed: Vec<NamedExpression> = workbook
        .names()
        .iter()
        .filter_map(|owner| {
            let parsed =
                parse_name(&owner.expression, dialect, Context { names: &name_refs }).ok()?;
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
    let readers = formulas_that_read_names(workbook, &name_refs, &new_lowered);
    for owner in renamed {
        workbook.set_name_expression(owner.scope, &owner.name, &owner.expression);
    }
    workbook.rename_name(scope, &target.name, new_name);
    for (sheet, pos) in readers {
        workbook.mark_formula_stale(sheet, pos)?;
    }
    Ok(())
}

/// The cells whose formula reads a defined name, or a name that is not defined and reads as
/// `new_lowered`, which the renamed name now answers to. Their text is not read again or changed.
fn formulas_that_read_names(
    workbook: &Workbook,
    names: &[&str],
    new_lowered: &str,
) -> Vec<(usize, CellPos)> {
    let dialect = dialect(workbook);
    let lowered_names: Vec<String> = names.iter().map(|name| name.to_lowercase()).collect();
    let mut found = Vec::new();
    for (index, view) in workbook.sheets().enumerate() {
        let mut reader = Reader::new(dialect, names);
        for (pos, cell) in view.cells_by_column() {
            let Some(formula) = cell.formula else {
                continue;
            };
            let Some((text, _)) = reader.text(&view, pos, formula) else {
                continue;
            };
            let lowered = text.to_lowercase();
            if !lowered_names.iter().any(|name| lowered.contains(name))
                && !lowered.contains(new_lowered)
            {
                continue;
            }
            let reads = Cell::new(false);
            let parsed = body(dialect, &text)
                .and_then(|source| parse(source, dialect, Context { names }).ok());
            if let Some(expression) = parsed {
                let Ok(_) = map_leaves(&expression, &mut |leaf| {
                    if let Kind::Name { text, defined } = leaf
                        && (*defined || text.to_lowercase() == new_lowered)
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
