//! Deleting and inserting rows and columns: both move the cells that follow and write again the
//! formulas and names that read them.

use sheetrs_core::{
    CellPos, EditError, FormulaRef, Line, MAX_COLS, MAX_ROWS, NamedExpression, Workbook,
};
use sheetrs_formula::{
    Axis as FormulaAxis, Context, Dialect, Edit, adjust_span, parse, parse_name, print,
};

use crate::Error;
use crate::axis::merged;
use crate::frame;
use crate::texts::{Reader, body, dialect, keep_reference_errors, text_of};

/// Which line of cells is deleted.
#[derive(Debug, Clone, Copy, PartialEq, Eq, Hash)]
pub(crate) enum Axis {
    Rows,
    Columns,
}

impl Axis {
    pub(crate) fn formula(self) -> FormulaAxis {
        match self {
            Self::Rows => FormulaAxis::Rows,
            Self::Columns => FormulaAxis::Columns,
        }
    }

    fn line(self) -> Line {
        match self {
            Self::Rows => Line::Rows,
            Self::Columns => Line::Columns,
        }
    }
}

impl From<EditError> for Error {
    fn from(error: EditError) -> Self {
        match error {
            EditError::ArrayCut => Self::ArrayFormula,
            EditError::Limit(limit) => Self::Limit(limit),
            EditError::OutOfRange => Self::SpanBeyondSheet,
            EditError::SharedFormulas => Self::SharedFormula,
            EditError::NoSheet => Self::NoSuchSheet(String::new()),
        }
    }
}

/// A formula that has to be given its text again: where it is and what it becomes.
struct Rewrite {
    sheet: usize,
    pos: CellPos,
    text: String,
    stale: bool,
}

/// What a change of lines asks of the formulas: the ones to give their text again, in the order to
/// apply them, and the sheets whose shared formulas are all written out.
struct Collected {
    rewrites: Vec<Rewrite>,
    unshared: Vec<usize>,
}

/// The formulas that have to be given their text again after `edit` in the sheet `target`:
/// the ones that read cells that move, the ones of other sheets that mention the target, and,
/// in every sheet with one of those, the shared ones, written out one by one.
fn collect(
    workbook: &Workbook,
    target: usize,
    edits: &[Edit],
    dialect: Dialect,
    sheet_refs: &[&str],
    name_refs: &[&str],
    moved_names: &[String],
) -> Result<Collected, Error> {
    let insertion = edits.iter().any(|edit| edit.is_insertion());
    let mention = sheet_refs[target].replace('\'', "''").to_lowercase();
    let mut collected = Collected {
        rewrites: Vec::new(),
        unshared: Vec::new(),
    };
    for (index, view) in workbook.sheets().enumerate() {
        let mut reader = Reader::new(dialect, name_refs);
        let mut changes: Vec<Rewrite> = Vec::new();
        let mut members: Vec<Rewrite> = Vec::new();
        let mut unreadable = false;
        for (pos, cell) in view.cells_by_column() {
            let Some(formula) = cell.formula else {
                continue;
            };
            let Some((text, shared)) = reader.text(&view, pos, formula) else {
                unreadable |= matches!(formula, FormulaRef::Shared { .. });
                continue;
            };
            // A range of sheets may take in the target without naming it, so any range is read
            // for an insertion.
            let lowered = text.to_lowercase();
            let names_target = lowered.contains(&mention);
            // A name that stands for other cells gives another result to the formulas that use it.
            let uses_moved_name = moved_names
                .iter()
                .any(|name| lowered.contains(name.as_str()));
            let mentions = index == target
                || names_target
                || uses_moved_name
                || (insertion && text.contains(':'));
            let rewritten = mentions
                .then(|| body(dialect, &text))
                .flatten()
                .and_then(|source| parse(source, dialect, Context { names: name_refs }).ok())
                .map(keep_reference_errors)
                .map(|expression| {
                    let after = edits.iter().fold(expression.clone(), |current, edit| {
                        adjust_span(&current, sheet_refs, index, *edit)
                    });
                    (after != expression).then(|| text_of(dialect, &after))
                });
            match rewritten {
                // What the formula reads changed, so its result is calculated again.
                Some(Some(moved)) => changes.push(Rewrite {
                    sheet: index,
                    pos,
                    text: moved,
                    stale: true,
                }),
                // The text stays, but a whole-line reference or `ROW` gives another result.
                Some(None) if (index != target && names_target) || uses_moved_name => {
                    changes.push(Rewrite {
                        sheet: index,
                        pos,
                        text,
                        stale: true,
                    });
                }
                _ if shared => members.push(Rewrite {
                    sheet: index,
                    pos,
                    text,
                    stale: cell.stale,
                }),
                _ => {}
            }
        }
        if index == target || !changes.is_empty() {
            if unreadable {
                return Err(Error::SharedFormula);
            }
            collected.unshared.push(index);
            collected.rewrites.extend(members);
            collected.rewrites.extend(changes);
        }
    }
    Ok(collected)
}

/// `runs` as the disjoint runs, in order, that delete the same lines: a run of no line goes, and
/// runs that overlap or touch are joined.
///
/// # Errors
///
/// [`Error::SpanBeyondSheet`] when a run ends past the lines a sheet can number.
pub(crate) fn normalized(runs: &[(u32, u32)]) -> Result<Vec<(u32, u32)>, Error> {
    let mut wide = Vec::with_capacity(runs.len());
    for (first, count) in runs.iter().filter(|(_, count)| *count != 0) {
        first.checked_add(*count).ok_or(Error::SpanBeyondSheet)?;
        wide.push((u64::from(*first), u64::from(*count)));
    }
    merged(wide)
        .into_iter()
        .map(|(first, count)| {
            Ok((
                u32::try_from(first).map_err(|_| Error::SpanBeyondSheet)?,
                u32::try_from(count).map_err(|_| Error::SpanBeyondSheet)?,
            ))
        })
        .collect()
}

/// Deletes the runs of rows or columns, each as its first line and how many follow, in the lines
/// of the sheet as they are before the deletion, as deleting them one by one from the last to
/// the first does, with the formulas and names of the workbook written again once. The runs are
/// taken as [`normalized`] says, so they may come in any order, overlap or be empty. Nothing
/// changes when the deletion cannot be done: everything that can fail is checked before the first
/// write. Returns the runs that were deleted.
pub(crate) fn delete_runs(
    workbook: &mut Workbook,
    sheet: &str,
    axis: Axis,
    runs: &[(u32, u32)],
) -> Result<Vec<(u32, u32)>, Error> {
    let target = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    let runs = normalized(runs)?;
    for (first, count) in &runs {
        workbook.check_deletion(target, axis.line(), *first, *count)?;
    }
    if runs.is_empty() {
        return Ok(runs);
    }
    let edits: Vec<Edit> = runs
        .iter()
        .rev()
        .map(|(first, count)| Edit::delete(target, axis.formula(), *first, *count))
        .collect();
    change_span(workbook, target, &edits)?;
    for (first, count) in runs.iter().rev() {
        workbook.delete_lines(target, axis.line(), *first, *count)?;
    }
    Ok(runs)
}

/// Inserts `count` empty rows or columns before `first` in the sheet called `sheet`, and
/// rewrites the formulas and names of the workbook that read the cells that move. Nothing
/// changes when the insertion cannot be done.
pub(crate) fn insert_lines(
    workbook: &mut Workbook,
    sheet: &str,
    axis: Axis,
    first: u32,
    count: u32,
) -> Result<(), Error> {
    let target = workbook
        .sheets()
        .position(|view| view.name() == sheet)
        .ok_or_else(|| Error::NoSuchSheet(sheet.to_owned()))?;
    if count == 0 {
        return Err(Error::EmptyInsertion);
    }
    let limit = match axis {
        Axis::Rows => MAX_ROWS,
        Axis::Columns => MAX_COLS,
    };
    if first.checked_add(count).is_none_or(|end| end > limit) {
        return Err(Error::SpanBeyondSheet);
    }
    // The span fits, so a cell with a value that would fall out is what is left to refuse.
    workbook
        .check_insertion(target, axis.line(), first, count)
        .map_err(|error| match error {
            EditError::OutOfRange => Error::InsertionPushesCellsOut,
            other => other.into(),
        })?;
    change_span(
        workbook,
        target,
        &[Edit::insert(target, axis.formula(), first, count)],
    )?;
    workbook.insert_lines(target, axis.line(), first, count)?;
    Ok(())
}

/// Writes again the formulas, names and frame of the workbook that read what the `edits` of the
/// sheet at index `target` move, the first edit first, and flags the sheet stale. The lines
/// themselves are moved by the caller.
fn change_span(workbook: &mut Workbook, target: usize, edits: &[Edit]) -> Result<(), Error> {
    let dialect = dialect(workbook);
    let sheet_names: Vec<String> = workbook
        .sheets()
        .map(|view| view.name().to_owned())
        .collect();
    let sheet_refs: Vec<&str> = sheet_names.iter().map(String::as_str).collect();
    let name_texts: Vec<String> = workbook
        .names()
        .iter()
        .map(|name| name.name.clone())
        .collect();
    let name_refs: Vec<&str> = name_texts.iter().map(String::as_str).collect();
    let mut moved_names: Vec<String> = Vec::new();
    let renamed: Vec<NamedExpression> = workbook
        .names()
        .iter()
        .map(|name| {
            let scope = name.scope.unwrap_or(0);
            let rewritten = parse_name(&name.expression, dialect, Context { names: &name_refs })
                .ok()
                .map(keep_reference_errors)
                .map(|expression| {
                    let after = edits.iter().fold(expression.clone(), |current, edit| {
                        adjust_span(&current, &sheet_refs, scope, *edit)
                    });
                    if after != expression {
                        moved_names.push(name.name.to_lowercase());
                    }
                    print(&after, dialect)
                });
            NamedExpression {
                expression: rewritten.unwrap_or_else(|| name.expression.clone()),
                ..name.clone()
            }
        })
        .collect();
    let collected = collect(
        workbook,
        target,
        edits,
        dialect,
        &sheet_refs,
        &name_refs,
        &moved_names,
    )?;
    // The writes that follow cannot fail once the tables are known to hold the new texts: a sheet
    // that is there, a cell that is a formula and the groups that were all written out.
    let bytes = collected
        .rewrites
        .iter()
        .map(|change| change.text.len())
        .sum();
    workbook.check_formula_room(collected.rewrites.len(), bytes)?;
    for change in collected.rewrites {
        workbook.set_formula_text(change.sheet, change.pos, &change.text, change.stale)?;
    }
    for index in collected.unshared {
        workbook.drop_shared_groups(index)?;
    }
    let rewrite_text = |edit: Edit| {
        let (sheet_refs, name_refs) = (&sheet_refs, &name_refs);
        move |formula: &str| {
            parse(formula, Dialect::Ooxml, Context { names: name_refs }).map_or_else(
                |_| formula.to_owned(),
                |expression| {
                    let expression = keep_reference_errors(expression);
                    let after = adjust_span(&expression, sheet_refs, target, edit);
                    if after == expression {
                        formula.to_owned()
                    } else {
                        print(&after, Dialect::Ooxml)
                    }
                },
            )
        }
    };
    workbook.mark_sheet_stale(target)?;
    workbook.edit_sheet_opaque(target, |opaque| {
        for part in [&mut opaque.frame.head, &mut opaque.frame.tail] {
            let mut text = String::from_utf8_lossy(part).into_owned();
            for edit in edits {
                text = frame::adjust(&text, *edit, &rewrite_text(*edit));
            }
            *part = text.into_bytes();
        }
    })?;
    for name in renamed {
        workbook.define_name_replacing(name);
    }
    Ok(())
}
