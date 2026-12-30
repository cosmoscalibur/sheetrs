//! Adding, copying, moving, deleting, hiding and showing sheets.

use std::convert::Infallible;

use sheetrs_core::{
    CellPos, MAX_COLS, MAX_ROWS, NamedExpression, Visibility, Workbook, is_same_name,
    uppercase_name,
};
use sheetrs_formula::ast::{Expr, Kind, Sheets};
use sheetrs_formula::{
    Context, Dialect, map_leaves, map_sheets, parse_as_loaded, parse_name_as_loaded, print,
};

use crate::notes;
use crate::rewrite::{Change, rewrite_formulas};
use crate::texts::{Reader, body, dialect, rewrite_rules, unshare};
use crate::{Clipboard, Error, SheetNameFault, clipboard, frame};

/// Hides the sheet called `sheet`. A sheet that is the only one shown stays shown, as in the
/// oracle, which ignores the request without an error.
pub(crate) fn hide_sheet(workbook: &mut Workbook, sheet: &str) -> Result<bool, Error> {
    let index = workbook
        .find_sheet_position(sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let others_shown = workbook
        .sheets()
        .enumerate()
        .any(|(other, view)| other != index && view.visibility() == Visibility::Visible);
    if others_shown {
        workbook.set_sheet_visibility(index, Visibility::Hidden)?;
    }
    // A sheet that was hidden already is as it was asked for.
    Ok(others_shown
        || workbook
            .sheets()
            .nth(index)
            .is_some_and(|view| view.visibility() != Visibility::Visible))
}

/// Shows the sheet called `sheet`, whether it was hidden or very hidden.
pub(crate) fn show_sheet(workbook: &mut Workbook, sheet: &str) -> Result<(), Error> {
    let index = workbook
        .find_sheet_position(sheet)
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
    workbook.find_sheet_position(name).is_some()
}

/// Adds a copy of the sheet called `sheet` at `position`, or last when `position` is beyond the
/// last. The copy is called `name`, or, when there is none, as the sheet with `_` and the first
/// number from 2 that makes the name new. It is shown whatever the sheet is, and it has the names
/// the sheet has as its own and the names of the workbook that stand for cells of the sheet, which
/// point at the copy instead. Every formula is calculated again, as the oracle does. When `name`
/// is not valid or a sheet has it, the error says so and the copy stays under the name it gets
/// without one, as `copyByName` leaves it.
pub(crate) fn duplicate_sheet(
    workbook: &mut Workbook,
    sheet: &str,
    name: Option<&str>,
    position: usize,
) -> Result<(), Error> {
    let from = workbook
        .find_sheet_position(sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let refused = name.and_then(|name| check_new_name(workbook, name).err());
    let name = match name {
        Some(name) if refused.is_none() => name.to_owned(),
        _ => default_copy_name(workbook, sheet),
    };
    let (copied, dropped) = copied_names(workbook, from, position, &name);
    let frame = clipboard::copied_frame(workbook, from);
    let everywhere = (
        CellPos { row: 0, col: 0 },
        CellPos {
            row: MAX_ROWS - 1,
            col: MAX_COLS - 1,
        },
    );
    let notes = notes::taken(workbook, from, everywhere);
    let index = workbook.duplicate_sheet(from, &name, position)?;
    if let Some(frame) = frame {
        clipboard::frame_copy(workbook, index, frame)?;
    }
    let placed: Vec<_> = notes.iter().map(|note| (note, note.offset)).collect();
    clipboard::put_notes(workbook, index, &placed)?;
    for mut copy in copied {
        copy.scope = Some(index);
        // The base cell of every name of the copy is on the copy.
        copy.base_sheet = index;
        workbook.define_name(copy);
    }
    if dropped {
        name_missing_as_error(workbook, index)?;
    }
    workbook.mark_formulas_stale();
    refused.map_or(Ok(()), Err)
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

/// A name of the workbook as the copy of a sheet reads it: the expression with its sheets
/// moved, whether it names the sheet copied, and the expression as it was.
type Moved = (String, bool, Expr);

/// Whether `expression` reads a cell or a range of cells.
fn reads_a_cell(expression: &Expr) -> bool {
    let mut found = false;
    sheetrs_formula::visit(expression, &mut |leaf| {
        found |= matches!(leaf, Kind::Reference(_));
    });
    found
}

/// Which of the names of the workbook the copy of a sheet takes: those that name the sheet, and
/// those that read one of them by its name, as many steps removed as there are. `skip` tells the
/// names that the sheet has of its own, which stay as they are.
fn names_taken(
    globals: &[(&NamedExpression, Option<Moved>)],
    skip: &dyn Fn(&str) -> bool,
) -> Vec<bool> {
    let mut taken: Vec<bool> = globals
        .iter()
        .map(|(name, moved)| {
            !skip(&name.name)
                && moved
                    .as_ref()
                    .is_some_and(|(_, names_sheet, _)| *names_sheet)
        })
        .collect();
    loop {
        let before = taken.iter().filter(|taken| **taken).count();
        for (place, (name, moved)) in globals.iter().enumerate() {
            let Some((_, _, parsed)) = moved else {
                continue;
            };
            if taken[place] || skip(&name.name) {
                continue;
            }
            let mut reads_taken = false;
            sheetrs_formula::visit(parsed, &mut |leaf| {
                if let Kind::Name {
                    text,
                    defined: true,
                } = leaf
                {
                    reads_taken |= globals
                        .iter()
                        .zip(&taken)
                        .any(|((other, _), is)| *is && is_same_name(&other.name, text));
                }
            });
            taken[place] = reads_taken;
        }
        if taken.iter().filter(|taken| **taken).count() == before {
            return taken;
        }
    }
}

/// Where the sheets of a workbook stand when the copy of the sheet at index `from` is placed at
/// `at`, and what a reference to a sheet names once the copy is in place.
struct Placement {
    from: usize,
    at: usize,
    copy: String,
    folded: Vec<String>,
    originals: Vec<String>,
}

impl Placement {
    fn new(workbook: &Workbook, from: usize, position: usize, copy: &str) -> Self {
        let originals: Vec<String> = workbook
            .sheets()
            .map(|view| view.name().to_owned())
            .collect();
        Self {
            from,
            at: position.min(originals.len()),
            copy: copy.to_owned(),
            folded: originals.iter().map(|name| uppercase_name(name)).collect(),
            originals,
        }
    }

    fn index_of(&self, sheet: &str) -> Option<usize> {
        let folded = uppercase_name(sheet);
        self.folded.iter().position(|other| *other == folded)
    }

    /// The sheet that a reference to `sheet` names: as the oracle gives it, the one at the index
    /// of the sheet it named once the copy is in place, and the copy for the sheet itself.
    fn moved(&self, sheet: &str) -> String {
        match self.index_of(sheet) {
            Some(old) if old == self.from || old == self.at => self.copy.clone(),
            Some(old) if old > self.at => self.originals[old - 1].clone(),
            _ => sheet.to_owned(),
        }
    }

    /// The sheet at `place` once the copy is in place.
    fn name_at(&self, place: usize) -> String {
        match place.cmp(&self.at) {
            std::cmp::Ordering::Equal => self.copy.clone(),
            std::cmp::Ordering::Greater => self.originals[place - 1].clone(),
            std::cmp::Ordering::Less => self.originals[place].clone(),
        }
    }

    /// The place that the sheet at `old` has once the copy is in place; the sheet copied is
    /// taken as the copy.
    fn after(&self, old: usize) -> usize {
        match old {
            old if old == self.from => self.at,
            old if old >= self.at => old + 1,
            old => old,
        }
    }

    /// What a reference to sheets becomes in the copy, and whether it names the sheet copied. A
    /// range of sheets keeps what its ends are, which follow their sheets, and the end that is the
    /// sheet copied is the copy; the ends are written in the order of the sheets.
    fn reference(
        &self,
        reference: &sheetrs_formula::ast::Reference,
    ) -> Option<(sheetrs_formula::ast::Reference, bool)> {
        let sheets = reference.sheets.as_ref()?;
        let first = self.index_of(&sheets.first);
        let Some(last) = &sheets.last else {
            let one = sheetrs_formula::ast::Reference {
                sheets: Some(Sheets {
                    first: self.moved(&sheets.first),
                    last: None,
                    repeated: sheets.repeated,
                    first_relative: sheets.first_relative,
                    last_relative: false,
                }),
                area: reference.area,
            };
            return Some((one, first == Some(self.from)));
        };
        let (first, last) = (first?, self.index_of(last)?);
        let covers = first.min(last) <= self.from && self.from <= first.max(last);
        let (one, other) = (self.after(first), self.after(last));
        let (low, high) = (one.min(other), one.max(other));
        let range = sheetrs_formula::ast::Reference {
            sheets: Some(Sheets {
                first: self.name_at(low),
                last: (low != high).then(|| self.name_at(high)),
                repeated: false,
                first_relative: sheets.first_relative,
                last_relative: sheets.last_relative,
            }),
            area: reference.area,
        };
        Some((range, covers))
    }
}

/// The names that the copy of the sheet at index `from`, placed at `position`, has: those scoped
/// to the sheet that stand for cells, and those of the workbook that cover the sheet or read one
/// that does, unless the sheet has one of the same name. The references to the sheet itself name
/// the copy. The second value tells that a name of the sheet was left out.
fn copied_names(
    workbook: &Workbook,
    from: usize,
    position: usize,
    copy: &str,
) -> (Vec<NamedExpression>, bool) {
    let dialect = dialect(workbook);
    let placement = Placement::new(workbook, from, position, copy);
    let defined: Vec<&str> = workbook
        .names()
        .iter()
        .map(|name| name.name.as_str())
        .collect();
    let sheets: Vec<&str> = workbook.sheets().map(|view| view.name()).collect();
    let context = Context {
        names: &defined,
        sheets: Some(&sheets),
    };
    let rewrite = |name: &NamedExpression| {
        let parsed = parse_name_as_loaded(&name.expression, dialect, context).ok()?;
        let mut names_sheet = false;
        let rewritten = map_leaves(&parsed, &mut |leaf| {
            let Kind::Reference(reference) = leaf else {
                return Ok::<_, Infallible>(None);
            };
            // A reference without sheet of a name based on the sheet copied reads that sheet.
            names_sheet |= reference.sheets.is_none() && name.base_sheet == from;
            Ok(placement.reference(reference).map(|(moved, covers)| {
                names_sheet |= covers;
                Kind::Reference(moved)
            }))
        });
        let Ok(rewritten) = rewritten;
        Some((print(&rewritten, dialect), names_sheet, parsed))
    };
    // A name of the sheet that stands for no cell, such as one that is another name, is not copied.
    let own_names = || {
        workbook
            .names()
            .iter()
            .filter(|name| name.scope == Some(from))
    };
    let mut copied: Vec<NamedExpression> = own_names()
        .filter_map(|name| match rewrite(name) {
            Some((text, _, parsed)) => reads_a_cell(&parsed).then(|| NamedExpression {
                expression: text,
                ..name.clone()
            }),
            None => Some(name.clone()),
        })
        .collect();
    let own = copied.len();
    let dropped = own != own_names().count();
    let globals: Vec<(&NamedExpression, Option<Moved>)> = workbook
        .names()
        .iter()
        .filter(|name| name.scope.is_none())
        .map(|name| (name, rewrite(name)))
        .collect();
    let own_has = |name: &str| {
        copied[..own]
            .iter()
            .any(|local| is_same_name(&local.name, name))
    };
    let taken = names_taken(&globals, &own_has);
    for ((name, moved), is) in globals.into_iter().zip(taken) {
        if let (true, Some((expression, _, _))) = (is, moved) {
            copied.push(NamedExpression {
                expression,
                ..name.clone()
            });
        }
    }
    (copied, dropped)
}

/// Writes `#NAME?` in the formulas of the sheet at `index` where they read a name that neither the
/// sheet nor the workbook defines, as the oracle writes the formulas of a copy that read a name of
/// the sheet that was not copied.
fn name_missing_as_error(workbook: &mut Workbook, index: usize) -> Result<(), Error> {
    let dialect = dialect(workbook);
    let defined: Vec<String> = workbook
        .names()
        .iter()
        .map(|name| name.name.clone())
        .collect();
    let defined_refs: Vec<&str> = defined.iter().map(String::as_str).collect();
    let sheet_names: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    let sheet_refs: Vec<&str> = sheet_names.iter().map(String::as_str).collect();
    let context = Context {
        names: &defined_refs,
        sheets: Some(&sheet_refs),
    };
    let exists = |text: &str| {
        workbook.names().iter().any(|name| {
            name.scope.is_none() || name.scope == Some(index)
        } && is_same_name(&name.name, text))
    };
    let mut reader = Reader::new(dialect, context);
    let mut edits: Vec<(CellPos, String)> = Vec::new();
    let has_groups = {
        let Some(view) = workbook.sheets().nth(index) else {
            return Ok(());
        };
        for (pos, cell) in view.cells_in(
            CellPos { row: 0, col: 0 },
            CellPos {
                row: MAX_ROWS - 1,
                col: MAX_COLS - 1,
            },
        ) {
            let Some(formula) = cell.formula else {
                continue;
            };
            let (text, _) = reader
                .text(&view, pos, formula)
                .ok_or(Error::SharedFormula)?;
            let Some(inner) = body(dialect, &text) else {
                continue;
            };
            let Ok(expression) = parse_as_loaded(inner, dialect, context) else {
                continue;
            };
            let rewritten = map_leaves(&expression, &mut |leaf| {
                Ok::<_, Infallible>(match leaf {
                    Kind::Name {
                        text,
                        defined: true,
                    } if !exists(text) => Some(Kind::Error("#NAME?".to_owned())),
                    _ => None,
                })
            });
            let Ok(rewritten) = rewritten;
            if rewritten != expression {
                let prefix = &text[..text.len() - inner.len()];
                edits.push((pos, format!("{prefix}{}", print(&rewritten, dialect))));
            }
        }
        view.has_shared_groups()
    };
    if edits.is_empty() {
        return Ok(());
    }
    if has_groups {
        unshare(workbook, index)?;
    }
    for (pos, text) in edits {
        workbook.set_formula_text(index, pos, &text, true)?;
    }
    Ok(())
}

/// What keeps `LibreOffice` from accepting `name` for a sheet, which has to be not empty, without
/// `/ [ ] : ? * \` and not start or end with an apostrophe; `None` when it accepts it.
pub(crate) fn sheet_name_fault(name: &str) -> Option<SheetNameFault> {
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
        .find_sheet_position(sheet)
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

/// The name that a reference to the sheet `reference` has after the sheet called `old`, folded
/// by [`uppercase_name`], is called `name`: formulas name a sheet without regard to case.
pub(crate) fn sheet_after_rename(reference: &str, old: &str, name: &str) -> String {
    if uppercase_name(reference) == old {
        name.to_owned()
    } else {
        reference.to_owned()
    }
}

/// Writes again, with `change`, the formulas that the package of an XLSX keeps as text and that
/// mention a sheet (`mention`, folded with its apostrophes doubled): the XML around the
/// cells of every sheet.
fn rewrite_packaged_formulas(
    workbook: &mut Workbook,
    context: Context<'_>,
    mention: &str,
    change: &dyn Fn(&Expr) -> Expr,
) -> Result<(), Error> {
    let rewrite_text = |formula: &str| {
        if !uppercase_name(formula).contains(mention) {
            return formula.to_owned();
        }
        parse_as_loaded(formula, Dialect::Ooxml, context).map_or_else(
            |_| formula.to_owned(),
            |expression| print(&change(&expression), Dialect::Ooxml),
        )
    };
    let placed = |formula: &str, _: Option<usize>| rewrite_text(formula);
    frame::rewrite_package_readers(workbook, &placed, &|sheet, range| {
        let quoted = format!("'{}'!{range}", sheet.replace('\'', "''"));
        let after = rewrite_text(&quoted);
        if after == quoted || after.contains("#REF") {
            return None;
        }
        let (name, range) = after.rsplit_once('!')?;
        let name = name
            .trim_start_matches('$')
            .trim_matches('\'')
            .replace("''", "'");
        Some((name, range.to_owned()))
    });
    let sheet_count = workbook.sheets().len();
    for at in 0..sheet_count {
        workbook.edit_sheet_opaque(at, |opaque| {
            for part in [&mut opaque.frame.head, &mut opaque.frame.tail] {
                let text = String::from_utf8_lossy(part).into_owned();
                let rewritten = frame::rewrite_formulas(&text, &rewrite_text);
                let rewritten = frame::rewrite_tagged(&rewritten, "xm:f", &rewrite_text);
                if rewritten != text {
                    *part = rewritten.into_bytes();
                }
            }
        })?;
    }
    Ok(())
}

/// Gives the sheet called `sheet` the name `name`. Every reference to it, in the formulas of all
/// sheets, in the names and in the formulas of the XML around the cells, reads the new name,
/// whatever the case it was written in; the text of `INDIRECT` stays. No result is calculated
/// again. What the clipboard holds follows the sheet. Nothing changes, and there is no error, when
/// `name` is not valid or another sheet has it, as when `XNamed::setName` is given it.
pub(crate) fn rename_sheet(
    workbook: &mut Workbook,
    held: &Clipboard,
    sheet: &str,
    name: &str,
) -> Result<bool, Error> {
    let index = workbook
        .find_sheet_position(sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let taken = workbook
        .sheets()
        .enumerate()
        .any(|(other, view)| other != index && is_same_name(view.name(), name));
    if sheet == name {
        return Ok(true);
    }
    if taken || sheet_name_fault(name).is_some() {
        return Ok(false);
    }
    let pending_cut = clipboard::pending_cut(workbook, held);
    let dialect = dialect(workbook);
    let old = uppercase_name(sheet);
    let mention = uppercase_name(&sheet.replace('\'', "''"));
    let name_texts: Vec<String> = workbook
        .names()
        .iter()
        .map(|defined| defined.name.clone())
        .collect();
    let name_refs: Vec<&str> = name_texts.iter().map(String::as_str).collect();
    let sheet_names: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    let sheet_refs: Vec<&str> = sheet_names.iter().map(String::as_str).collect();
    let context = Context {
        names: &name_refs,
        sheets: Some(&sheet_refs),
    };
    let renamed_names: Vec<NamedExpression> = workbook
        .names()
        .iter()
        .filter(|defined| uppercase_name(&defined.expression).contains(&mention))
        .filter_map(|defined| {
            let parsed = parse_name_as_loaded(&defined.expression, dialect, context).ok()?;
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
        context,
        &|text| uppercase_name(text).contains(&mention),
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
        rewrite_rules(workbook, context, &|expression, _| {
            map_sheets(expression, &mut |reference| {
                sheet_after_rename(reference, &old, name)
            })
        })?;
        rewrite_packaged_formulas(workbook, context, &mention, &|expression| {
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
    clipboard::after_sheet_rename(workbook, held, pending_cut, sheet, name);
    Ok(true)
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
    let index_of = |name: &str| order.iter().position(|sheet| is_same_name(sheet, name));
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
    let one = is_same_name(&first_name, &last_name);
    Some(Kind::Reference(sheetrs_formula::ast::Reference {
        sheets: Some(Sheets {
            first: first_name,
            last: (!one).then_some(last_name),
            repeated: false,
            first_relative: sheets.first_relative,
            last_relative: !one && sheets.last_relative,
        }),
        area: reference.area,
    }))
}

/// The expression of a name whose base cell is on a sheet that is deleted: its references
/// without sheet, which read the sheet of that cell, are references that are not there.
fn without_base_sheet(expression: &Expr) -> Expr {
    let lost = map_leaves(expression, &mut |leaf| {
        Ok::<_, Infallible>(match leaf {
            Kind::Reference(reference) if reference.sheets.is_none() => {
                Some(Kind::ReferenceError(None))
            }
            _ => None,
        })
    });
    match lost {
        Ok(changed) => changed,
        Err(never) => match never {},
    }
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

/// What a reference to sheets reads once the sheet at `deleted` of `order` is gone, as a formula
/// of the clipboard reads it: the clipboard keeps the position of each sheet, so a reference reads
/// whatever sheet now has the position, and the error of a reference that is not there when no
/// sheet does.
fn reading_by_position(leaf: &Kind, order: &[String], deleted: usize) -> Option<Kind> {
    let Kind::Reference(reference) = leaf else {
        return None;
    };
    let sheets = reference.sheets.as_ref()?;
    let index_of = |name: &str| order.iter().position(|sheet| is_same_name(sheet, name));
    let now = |position: usize| {
        let shifted = if position < deleted {
            position
        } else {
            position + 1
        };
        order.get(shifted).cloned()
    };
    let first = index_of(&sheets.first)?;
    let last = match &sheets.last {
        Some(last) => index_of(last)?,
        None => first,
    };
    let (Some(first_name), Some(last_name)) = (now(first), now(last)) else {
        return Some(Kind::ReferenceError(None));
    };
    let one = is_same_name(&first_name, &last_name);
    Some(Kind::Reference(sheetrs_formula::ast::Reference {
        sheets: Some(Sheets {
            first: first_name,
            last: (!one).then_some(last_name),
            repeated: false,
            first_relative: sheets.first_relative,
            last_relative: !one && sheets.last_relative,
        }),
        area: reference.area,
    }))
}

/// The expression of a formula of the clipboard with what each reference to sheets reads after the
/// sheet at `deleted` is gone, as [`reading_by_position`] says.
pub(crate) fn after_deletion_by_position(
    expression: &Expr,
    order: &[String],
    deleted: usize,
) -> Expr {
    match map_leaves(expression, &mut |leaf| {
        Ok::<_, Infallible>(reading_by_position(leaf, order, deleted))
    }) {
        Ok(changed) => changed,
        Err(never) => match never {},
    }
}

/// Deletes the sheet called `sheet`, found without regard to case, with the names scoped to it.
/// What the formulas, the names and the XML around the cells read of it is the error of a
/// reference that is not there, and a run of sheets that has it at one end loses it. Every formula
/// is calculated again. When no other sheet is shown, the first one that is left is shown and
/// active. Nothing changes when the sheet cannot be deleted.
pub(crate) fn delete_sheet(
    workbook: &mut Workbook,
    held: &Clipboard,
    sheet: &str,
) -> Result<(), Error> {
    let index = workbook
        .find_sheet_position(sheet)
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
    let mention = uppercase_name(&order[index].replace('\'', "''"));
    let name_texts: Vec<String> = workbook
        .names()
        .iter()
        .map(|defined| defined.name.clone())
        .collect();
    let name_refs: Vec<&str> = name_texts.iter().map(String::as_str).collect();
    let order_refs: Vec<&str> = order.iter().map(String::as_str).collect();
    let context = Context {
        names: &name_refs,
        sheets: Some(&order_refs),
    };
    let changed_names: Vec<NamedExpression> = workbook
        .names()
        .iter()
        .filter(|defined| {
            defined.scope != Some(index)
                && (defined.base_sheet == index
                    || uppercase_name(&defined.expression).contains(&mention))
        })
        .filter_map(|defined| {
            let parsed = parse_name_as_loaded(&defined.expression, dialect, context).ok()?;
            let mut changed = after_deletion(&parsed, &order, index);
            if defined.base_sheet == index {
                changed = without_base_sheet(&changed);
            }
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
                context,
                &|text| uppercase_name(text).contains(&mention),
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
            rewrite_rules(workbook, context, &|expression, _| {
                after_deletion(expression, &order, index)
            })?;
            rewrite_packaged_formulas(workbook, context, &mention, &|expression| {
                after_deletion(expression, &order, index)
            })?;
            if none_other_shown {
                workbook.set_active_sheet(0)?;
            }
            Ok(())
        });
    if let Err(error) = deleted {
        workbook.restore(backup);
        return Err(error);
    }
    workbook.mark_formulas_stale();
    clipboard::after_sheet_deletion(workbook, held, pending_cut, &order, index);
    Ok(())
}
