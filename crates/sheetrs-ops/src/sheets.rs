//! Adding, copying, moving, hiding and showing sheets.

use sheetrs_core::{NamedExpression, Visibility, Workbook};
use sheetrs_formula::{Context, map_sheets, parse_name, print};

use crate::Error;
use crate::texts::dialect;

/// Hides the sheet called `sheet`. A sheet that is the only one shown stays shown, as in the
/// oracle, which ignores the request without an error.
pub(crate) fn hide_sheet(workbook: &mut Workbook, sheet: &str) -> Result<(), Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let others_shown = workbook
        .sheets()
        .enumerate()
        .any(|(other, view)| other != index && view.visibility() == Visibility::Visible);
    if others_shown {
        workbook.set_sheet_visibility(index, Visibility::Hidden)?;
    }
    Ok(())
}

/// Shows the sheet called `sheet`, whether it was hidden or very hidden.
pub(crate) fn show_sheet(workbook: &mut Workbook, sheet: &str) -> Result<(), Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    workbook.set_sheet_visibility(index, Visibility::Visible)?;
    Ok(())
}

/// Adds an empty sheet called `name` at `position`, or last when `position` is beyond the last.
/// Every formula is calculated again, as the oracle does.
pub(crate) fn add_sheet(workbook: &mut Workbook, name: &str, position: usize) -> Result<(), Error> {
    check_new_name(workbook, name)?;
    workbook.add_sheet(name, position);
    workbook.mark_formulas_stale();
    Ok(())
}

/// Confirms that `name` is a valid name for a sheet that no sheet of the workbook has, without
/// regard to case.
fn check_new_name(workbook: &Workbook, name: &str) -> Result<(), Error> {
    if !is_valid_sheet_name(name) {
        return Err(Error::InvalidSheetName(name.to_owned()));
    }
    if sheet_exists(workbook, name) {
        return Err(Error::SheetExists(name.to_owned()));
    }
    Ok(())
}

/// Whether a sheet of the workbook is called `name`, without regard to case.
fn sheet_exists(workbook: &Workbook, name: &str) -> bool {
    let lowered = name.to_lowercase();
    workbook
        .sheets()
        .any(|view| view.name().to_lowercase() == lowered)
}

/// Adds a copy of the sheet called `sheet` at `position`, or last when `position` is beyond the
/// last. The copy is called `name`, or, when there is none, as the sheet with `_` and the first
/// number from 2 that makes the name new. It is shown whatever the sheet is, and it has the names
/// the sheet has as its own and the names of the workbook that stand for cells of the sheet, which
/// point at the copy instead. Every formula is calculated again, as the oracle does. Nothing
/// changes when the copy cannot be made.
pub(crate) fn duplicate_sheet(
    workbook: &mut Workbook,
    sheet: &str,
    name: Option<&str>,
    position: usize,
) -> Result<(), Error> {
    let from = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let name = match name {
        Some(name) => {
            check_new_name(workbook, name)?;
            name.to_owned()
        }
        None => default_copy_name(workbook, sheet),
    };
    let copied = copied_names(workbook, from, position, &name);
    let index = workbook.duplicate_sheet(from, &name, position)?;
    for mut copy in copied {
        copy.scope = Some(index);
        workbook.define_name(copy);
    }
    workbook.mark_formulas_stale();
    Ok(())
}

/// The name that the oracle gives the copy of `sheet` when it is not given one: `sheet`, `_` and
/// the first number from 2 that no sheet has it with, without regard to case.
fn default_copy_name(workbook: &Workbook, sheet: &str) -> String {
    let mut number = 2_u32;
    loop {
        let candidate = format!("{sheet}_{number}");
        if !sheet_exists(workbook, &candidate) {
            return candidate;
        }
        number += 1;
    }
}

/// The names that the copy of the sheet at index `from`, placed at `position`, has: those scoped
/// to the sheet, and those of the workbook that name the sheet unless the sheet has one of the
/// same name. The sheet that each of their references names is, as the oracle gives it, the one
/// that is at the index of the sheet it named once the copy is in place; the references to the
/// sheet itself name the copy.
fn copied_names(
    workbook: &Workbook,
    from: usize,
    position: usize,
    copy: &str,
) -> Vec<NamedExpression> {
    let dialect = dialect(workbook);
    let sheets: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_lowercase())
        .collect();
    let originals: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    let at = position.min(sheets.len());
    let defined: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let index_of = |sheet: &str| {
        let lowered = sheet.to_lowercase();
        sheets.iter().position(|other| *other == lowered)
    };
    let moved = |sheet: &str| match index_of(sheet) {
        Some(old) if old == from || old == at => copy.to_owned(),
        Some(old) if old > at => originals[old - 1].clone(),
        _ => sheet.to_owned(),
    };
    let rewrite = |name: &NamedExpression| {
        let parsed = parse_name(&name.expression, dialect, Context { names: &defined }).ok()?;
        let mut names_sheet = false;
        let expression = print(
            &map_sheets(&parsed, &mut |sheet| {
                names_sheet |= index_of(sheet) == Some(from);
                moved(sheet)
            }),
            dialect,
        );
        Some((expression, names_sheet))
    };
    let mut copied: Vec<NamedExpression> = workbook
        .names()
        .iter()
        .filter(|name| name.scope == Some(from))
        .map(|name| NamedExpression {
            expression: rewrite(name).map_or_else(|| name.expression.clone(), |(text, _)| text),
            ..name.clone()
        })
        .collect();
    let own = copied.len();
    for name in workbook.names().iter().filter(|name| name.scope.is_none()) {
        let lowered = name.name.to_lowercase();
        let shadowed = copied[..own]
            .iter()
            .any(|local| local.name.to_lowercase() == lowered);
        if let Some((expression, true)) = rewrite(name).filter(|_| !shadowed) {
            copied.push(NamedExpression {
                expression,
                ..name.clone()
            });
        }
    }
    copied
}

/// Whether `LibreOffice` accepts `name` for a sheet: not empty, without `/ [ : ? * \` and not
/// starting with an apostrophe.
fn is_valid_sheet_name(name: &str) -> bool {
    !name.is_empty() && !name.starts_with('\'') && !name.contains(['/', '[', ':', '?', '*', '\\'])
}

/// Moves the sheet called `sheet` so that it ends at `position`, or last when `position` is
/// beyond the last. Every formula is calculated again, as the oracle does.
pub(crate) fn move_sheet(
    workbook: &mut Workbook,
    sheet: &str,
    position: usize,
) -> Result<(), Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    workbook.move_sheet(index, position)?;
    workbook.mark_formulas_stale();
    Ok(())
}
