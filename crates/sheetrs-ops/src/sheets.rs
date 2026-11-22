//! Adding, copying, moving, deleting, hiding and showing sheets.

use std::convert::Infallible;

use sheetrs_core::{NamedExpression, Visibility, Workbook};
use sheetrs_formula::ast::{Expr, Kind, Sheets};
use sheetrs_formula::{Context, Dialect, map_leaves, map_sheets, parse, parse_name, print};

use crate::rewrite::{Change, rewrite_formulas};
use crate::selection::Selection;
use crate::texts::dialect;
use crate::{Clipboard, Error, SheetNameFault, clipboard, frame};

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
    if let Some(fault) = sheet_name_fault(name) {
        return Err(Error::InvalidSheetName {
            name: name.to_owned(),
            fault,
        });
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

/// What keeps `LibreOffice` from accepting `name` for a sheet, which has to be not empty, without
/// `/ [ ] : ? * \` and not start or end with an apostrophe; `None` when it accepts it.
fn sheet_name_fault(name: &str) -> Option<SheetNameFault> {
    if name.is_empty() {
        return Some(SheetNameFault::Empty);
    }
    if name.starts_with('\'') || name.ends_with('\'') {
        return Some(SheetNameFault::EdgeApostrophe);
    }
    name.chars()
        .find(|c| matches!(c, '/' | '[' | ']' | ':' | '?' | '*' | '\\'))
        .map(SheetNameFault::Character)
}

/// Moves the sheet called `sheet` so that it ends at `position`, or last when `position` is
/// beyond the last. Every formula is calculated again when the order of the sheets changes, as the
/// oracle does.
pub(crate) fn move_sheet(
    workbook: &mut Workbook,
    sheet: &str,
    position: usize,
) -> Result<(), Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let before: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    workbook.move_sheet(index, position)?;
    if workbook
        .sheets()
        .map(|view| view.name())
        .ne(before.iter().map(String::as_str))
    {
        workbook.mark_formulas_stale();
    }
    Ok(())
}

/// The name that a reference to the sheet `reference` has after the sheet called `old`, in lower
/// case, is called `name`: formulas name a sheet without regard to case.
pub(crate) fn sheet_after_rename(reference: &str, old: &str, name: &str) -> String {
    if reference.to_lowercase() == old {
        name.to_owned()
    } else {
        reference.to_owned()
    }
}

/// Writes again, with `change`, the formulas that the package of an XLSX keeps as text and that
/// mention a sheet (`mention`, in lower case with its apostrophes doubled): the XML around the
/// cells of every sheet and the defined names that the model does not hold.
fn rewrite_packaged_formulas(
    workbook: &mut Workbook,
    name_refs: &[&str],
    mention: &str,
    change: &dyn Fn(&Expr) -> Expr,
) -> Result<(), Error> {
    let rewrite_text = |formula: &str| {
        if !formula.to_lowercase().contains(mention) {
            return formula.to_owned();
        }
        parse(formula, Dialect::Ooxml, Context { names: name_refs }).map_or_else(
            |_| formula.to_owned(),
            |expression| print(&change(&expression), Dialect::Ooxml),
        )
    };
    let sheet_count = workbook.sheets().len();
    for at in 0..sheet_count {
        workbook.edit_sheet_opaque(at, |opaque| {
            for part in [&mut opaque.frame.head, &mut opaque.frame.tail] {
                let text = String::from_utf8_lossy(part).into_owned();
                let rewritten = frame::rewrite_formulas(&text, &rewrite_text);
                if rewritten != text {
                    *part = rewritten.into_bytes();
                }
            }
        })?;
    }
    if let Some(package) = workbook.opaque() {
        let defined_names: Vec<String> = package
            .defined_names
            .iter()
            .map(|element| frame::rewrite_element_text(element, &rewrite_text))
            .collect();
        if defined_names != package.defined_names {
            let mut package = package.clone();
            package.defined_names = defined_names;
            workbook.set_opaque(package);
        }
    }
    Ok(())
}

/// Gives the sheet called `sheet` the name `name`. Every reference to it, in the formulas of all
/// sheets, in the names and in the formulas of the XML around the cells, reads the new name,
/// whatever the case it was written in; the text of `INDIRECT` stays. No result is calculated
/// again. What the clipboard and the selection hold follows the sheet. Nothing changes when the
/// sheet cannot be renamed.
pub(crate) fn rename_sheet(
    workbook: &mut Workbook,
    selection: &mut Selection,
    held: &Clipboard,
    sheet: &str,
    name: &str,
) -> Result<(), Error> {
    let index = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    if let Some(fault) = sheet_name_fault(name) {
        return Err(Error::InvalidSheetName {
            name: name.to_owned(),
            fault,
        });
    }
    let lowered = name.to_lowercase();
    if workbook
        .sheets()
        .enumerate()
        .any(|(other, view)| other != index && view.name().to_lowercase() == lowered)
    {
        return Err(Error::SheetExists(name.to_owned()));
    }
    if sheet == name {
        return Ok(());
    }
    let pending_cut = clipboard::pending_cut(workbook, held);
    let dialect = dialect(workbook);
    let old = sheet.to_lowercase();
    let mention = sheet.replace('\'', "''").to_lowercase();
    let name_texts: Vec<String> = workbook
        .names()
        .iter()
        .map(|defined| defined.name.clone())
        .collect();
    let name_refs: Vec<&str> = name_texts.iter().map(String::as_str).collect();
    let renamed_names: Vec<NamedExpression> = workbook
        .names()
        .iter()
        .filter(|defined| defined.expression.to_lowercase().contains(&mention))
        .filter_map(|defined| {
            let parsed =
                parse_name(&defined.expression, dialect, Context { names: &name_refs }).ok()?;
            let renamed = map_sheets(&parsed, &mut |reference| {
                sheet_after_rename(reference, &old, name)
            });
            (renamed != parsed).then(|| NamedExpression {
                expression: print(&renamed, dialect),
                ..defined.clone()
            })
        })
        .collect();
    let backup = workbook.clone();
    let renamed = rewrite_formulas(
        workbook,
        &name_refs,
        &|text| text.to_lowercase().contains(&mention),
        &|expression, stale| {
            let renamed = map_sheets(expression, &mut |reference| {
                sheet_after_rename(reference, &old, name)
            });
            (renamed != *expression).then_some(Change {
                expression: renamed,
                stale,
            })
        },
    )
    .and_then(|()| {
        for defined in renamed_names {
            workbook.set_name_expression(defined.scope, &defined.name, &defined.expression);
        }
        rewrite_packaged_formulas(workbook, &name_refs, &mention, &|expression| {
            map_sheets(expression, &mut |reference| {
                sheet_after_rename(reference, &old, name)
            })
        })?;
        Ok(workbook.rename_sheet(index, name)?)
    });
    if let Err(error) = renamed {
        // A step that fails after another has written leaves the workbook as it was.
        workbook.restore(backup);
        return Err(error);
    }
    selection.after_sheet_rename(sheet, name);
    clipboard::after_sheet_rename(workbook, held, pending_cut, sheet, name);
    Ok(())
}

/// What a reference to sheets reads once the sheet at `deleted` of `order` (the names of the
/// sheets before the deletion) is gone: the error of a reference that is not there when it reads
/// only that sheet, and a run of sheets that has the sheet at one end begins or ends at its
/// neighbour on the side of the other end. A run that has the sheet inside, and a reference
/// that does not read it, stay as they are.
fn reading_after_deletion(leaf: &Kind, order: &[String], deleted: usize) -> Option<Kind> {
    let Kind::Reference(reference) = leaf else {
        return None;
    };
    let sheets = reference.sheets.as_ref()?;
    let index_of = |name: &str| {
        let lowered = name.to_lowercase();
        order
            .iter()
            .position(|sheet| sheet.to_lowercase() == lowered)
    };
    let first = index_of(&sheets.first)?;
    let last = match &sheets.last {
        Some(last) => index_of(last)?,
        None => first,
    };
    if first != deleted && last != deleted {
        return None;
    }
    let other_end = if first == deleted { last } else { first };
    if other_end == deleted {
        return Some(Kind::ReferenceError(None));
    }
    let neighbour = order[if other_end > deleted {
        deleted + 1
    } else {
        deleted - 1
    }]
    .clone();
    let (first_name, last_name) = if first == deleted {
        (neighbour, sheets.last.clone().unwrap_or_default())
    } else {
        (sheets.first.clone(), neighbour)
    };
    let one = first_name.to_lowercase() == last_name.to_lowercase();
    Some(Kind::Reference(sheetrs_formula::ast::Reference {
        sheets: Some(Sheets {
            first: first_name,
            last: (!one).then_some(last_name),
        }),
        area: reference.area,
    }))
}

/// The expression with what each reference to sheets reads after the sheet at `deleted` is gone.
pub(crate) fn after_deletion(expression: &Expr, order: &[String], deleted: usize) -> Expr {
    match map_leaves(expression, &mut |leaf| {
        Ok::<_, Infallible>(reading_after_deletion(leaf, order, deleted))
    }) {
        Ok(changed) => changed,
        Err(never) => match never {},
    }
}

/// Deletes the sheet called `sheet`, found without regard to case, with the names scoped to it.
/// What the formulas, the names and the XML around the cells read of it is the error of a
/// reference that is not there, and a run of sheets that has it at one end loses it. Every formula
/// is calculated again. When no other sheet is shown, the first one that is left is. What the
/// selection holds of the sheet is dropped. Nothing changes when the sheet cannot be deleted.
pub(crate) fn delete_sheet(
    workbook: &mut Workbook,
    selection: &mut Selection,
    held: &Clipboard,
    sheet: &str,
) -> Result<(), Error> {
    let lowered = sheet.to_lowercase();
    let index = workbook
        .sheets()
        .position(|view| view.name().to_lowercase() == lowered)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    if workbook.sheets().len() == 1 {
        return Err(Error::LastSheet);
    }
    let order: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    let none_other_shown = workbook
        .sheets()
        .enumerate()
        .all(|(other, view)| other == index || view.visibility() != Visibility::Visible);
    let dialect = dialect(workbook);
    let mention = order[index].replace('\'', "''").to_lowercase();
    let name_texts: Vec<String> = workbook
        .names()
        .iter()
        .map(|defined| defined.name.clone())
        .collect();
    let name_refs: Vec<&str> = name_texts.iter().map(String::as_str).collect();
    let changed_names: Vec<NamedExpression> = workbook
        .names()
        .iter()
        .filter(|defined| {
            defined.scope != Some(index) && defined.expression.to_lowercase().contains(&mention)
        })
        .filter_map(|defined| {
            let parsed =
                parse_name(&defined.expression, dialect, Context { names: &name_refs }).ok()?;
            let changed = after_deletion(&parsed, &order, index);
            (changed != parsed).then(|| NamedExpression {
                expression: print(&changed, dialect),
                scope: defined
                    .scope
                    .map(|scope| scope - usize::from(scope > index)),
                ..defined.clone()
            })
        })
        .collect();
    let pending_cut = clipboard::pending_cut(workbook, held);
    let backup = workbook.clone();
    let deleted = workbook
        .remove_sheet(index)
        .map_err(Error::from)
        .and_then(|()| {
            rewrite_formulas(
                workbook,
                &name_refs,
                &|text| text.to_lowercase().contains(&mention),
                &|expression, _| {
                    let changed = after_deletion(expression, &order, index);
                    (changed != *expression).then_some(Change {
                        expression: changed,
                        stale: true,
                    })
                },
            )
        })
        .and_then(|()| {
            for defined in changed_names {
                workbook.set_name_expression(defined.scope, &defined.name, &defined.expression);
            }
            rewrite_packaged_formulas(workbook, &name_refs, &mention, &|expression| {
                after_deletion(expression, &order, index)
            })?;
            if none_other_shown {
                workbook.set_sheet_visibility(0, Visibility::Visible)?;
            }
            Ok(())
        });
    if let Err(error) = deleted {
        workbook.restore(backup);
        return Err(error);
    }
    workbook.mark_formulas_stale();
    selection.after_sheet_deletion(&order[index]);
    clipboard::after_sheet_deletion(workbook, held, pending_cut, &order, index);
    Ok(())
}
