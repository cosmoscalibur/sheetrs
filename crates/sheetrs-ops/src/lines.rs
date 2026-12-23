//! Deleting and inserting rows and columns: both move the cells that follow and write again the
//! formulas and names that read them.

use sheetrs_core::{
    CellPos, EditError, FormulaRef, Line, MAX_COLS, MAX_ROWS, NamedExpression, SheetView, ValueRef,
    Workbook, is_same_name, uppercase_name,
};
use sheetrs_formula::{
    Axis as FormulaAxis, Context, Dialect, Edit, adjust_span, parse_as_loaded,
    parse_name_as_loaded, print, reads_changed_cells, reads_own_position, rename_table_columns,
    rewrite_references, uses_name,
};

use crate::Error;

use crate::axis::merged;
use crate::frame;
use crate::texts::{Reader, body, dialect, keep_reference_errors, rewrite_rules, text_of};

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
    /// Whether it was stale before.
    stale: bool,
    /// Whether the change makes it calculate again, as `LibreOffice` does with a formula that reads
    /// cells that the change removes or that gain cells, that calls `ROW` or `COLUMN` and moves,
    /// or that uses a name whose cells changed.
    dirty: bool,
}

/// Whether the formula `expression` of the cell at `pos` in the sheet at `index` is calculated again
/// after `edits`, applied one after the other.
fn is_dirtied(
    expression: &sheetrs_formula::ast::Expr,
    index: usize,
    pos: CellPos,
    edits: &[Edit],
    sheet_refs: &[&str],
    moved_names: &[String],
) -> bool {
    let mut dirty = !moved_names.is_empty() && uses_name(expression, moved_names);
    let positional = reads_own_position(expression);
    let mut current = expression.clone();
    let mut here = pos;
    for edit in edits {
        dirty |= reads_changed_cells(&current, sheet_refs, index, *edit);
        if edit.sheet() == index {
            let line = match edit.axis() {
                FormulaAxis::Rows => &mut here.row,
                FormulaAxis::Columns => &mut here.col,
            };
            if let Some(after) = edit.moved(*line) {
                dirty |= positional && after != *line;
                *line = after;
            }
        }
        current = adjust_span(&current, sheet_refs, index, *edit);
    }
    dirty
}

/// The text of a formula to be searched for names as the office tells them apart, which is uppercased
/// only when it holds characters beyond ASCII: ASCII text is compared as it is, without case.
struct SearchableText<'a> {
    text: &'a str,
    uppercased: Option<String>,
}

impl<'a> SearchableText<'a> {
    fn new(text: &'a str) -> Self {
        Self {
            text,
            uppercased: (!text.is_ascii()).then(|| uppercase_name(text)),
        }
    }

    /// Whether the uppercased text holds `needle`, which is uppercased.
    fn contains(&self, needle: &str) -> bool {
        if let Some(uppercased) = &self.uppercased {
            return uppercased.contains(needle);
        }
        // ASCII text folds to ASCII, so a needle beyond ASCII is not in it.
        needle.is_ascii()
            && (needle.is_empty()
                || self
                    .text
                    .as_bytes()
                    .windows(needle.len())
                    .any(|window| window.eq_ignore_ascii_case(needle.as_bytes())))
    }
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
    (edits, column_renames): (&[Edit], &ColumnRenames),
    dialect: Dialect,
    sheet_refs: &[&str],
    name_refs: &[&str],
    moved_names: &[String],
) -> Result<Collected, Error> {
    let scope = Scope {
        target,
        edits,
        dialect,
        sheet_refs,
        name_refs,
        moved_names,
        column_renames,
        inner: target > 0 && target + 1 < sheet_refs.len(),
        mention: uppercase_name(&sheet_refs[target].replace('\'', "''")),
    };
    let mut collected = Collected {
        rewrites: Vec::new(),
        unshared: Vec::new(),
    };
    for (index, view) in workbook.sheets().enumerate() {
        let scanned = scan_sheet(&scope, &view, index, sheetrs_core::threads_for(view.len()));
        if scope.is_edited(index) || !scanned.changes.is_empty() {
            if scanned.unreadable {
                return Err(Error::SharedFormula);
            }
            collected.unshared.push(index);
            collected.rewrites.extend(scanned.members);
            collected.rewrites.extend(scanned.changes);
        }
    }
    Ok(collected)
}

/// What a change of lines in the sheet `target` asks of the formulas of every sheet.
struct Scope<'a> {
    target: usize,
    edits: &'a [Edit],
    dialect: Dialect,
    sheet_refs: &'a [&'a str],
    name_refs: &'a [&'a str],
    moved_names: &'a [String],
    column_renames: &'a ColumnRenames,
    /// Whether the target has sheets on both sides, so that a range of sheets may take it in
    /// without naming it.
    inner: bool,
    /// How a formula names the target sheet, in lowercase.
    mention: String,
}

impl<'a> Scope<'a> {
    /// Whether the lines of the sheet at `index` change.
    fn is_edited(&self, index: usize) -> bool {
        index == self.target && !self.edits.is_empty()
    }

    /// The names and the sheets that the formulas are read with.
    fn context(&self) -> Context<'a> {
        Context {
            names: self.name_refs,
            sheets: Some(self.sheet_refs),
        }
    }
}

/// The character between a sheet and its cells in a reference of `dialect`, which a reference to a
/// range of sheets holds.
fn pick_sheet_separator(dialect: Dialect) -> char {
    match dialect {
        Dialect::Ooxml => '!',
        Dialect::OpenFormula => '.',
    }
}

/// The formulas of one sheet to give their text again, and the shared ones that are written out.
struct Scanned {
    changes: Vec<Rewrite>,
    members: Vec<Rewrite>,
    unreadable: bool,
}

/// The formulas of the sheet at `index` that have to be given their text again, read by `threads`
/// threads that find the same formulas, in the same order, that one thread would.
fn scan_sheet(scope: &Scope<'_>, view: &SheetView<'_>, index: usize, threads: usize) -> Scanned {
    let parts: Vec<Part> = if threads == 1 {
        vec![scan_part(scope, view, index, (0, 1))]
    } else {
        std::thread::scope(|threads_scope| {
            let handles: Vec<_> = (0..threads)
                .map(|turn| {
                    threads_scope.spawn(move || scan_part(scope, view, index, (turn, threads)))
                })
                .collect();
            handles
                .into_iter()
                .map(|handle| match handle.join() {
                    Ok(part) => part,
                    Err(panic) => std::panic::resume_unwind(panic),
                })
                .collect()
        })
    };
    let mut changes: Vec<(usize, Rewrite)> = Vec::new();
    let mut members: Vec<(usize, Rewrite)> = Vec::new();
    let mut unreadable = false;
    for part in parts {
        changes.extend(part.changes);
        members.extend(part.members);
        unreadable |= part.unreadable;
    }
    changes.sort_by_key(|(ordinal, _)| *ordinal);
    members.sort_by_key(|(ordinal, _)| *ordinal);
    Scanned {
        changes: changes.into_iter().map(|(_, change)| change).collect(),
        members: members.into_iter().map(|(_, change)| change).collect(),
        unreadable,
    }
}

/// What one thread found: the formulas, each with its place among the formulas of the sheet.
struct Part {
    changes: Vec<(usize, Rewrite)>,
    members: Vec<(usize, Rewrite)>,
    unreadable: bool,
}

/// The formulas of the sheet at `index` that the thread number `turn` of `turns` reads: the ones
/// whose place among the formulas of the sheet leaves `turn` when divided by `turns`.
fn scan_part(
    scope: &Scope<'_>,
    view: &SheetView<'_>,
    index: usize,
    (turn, turns): (usize, usize),
) -> Part {
    let mut reader = Reader::new(scope.dialect, scope.context());
    let mut part = Part {
        changes: Vec::new(),
        members: Vec::new(),
        unreadable: false,
    };
    let formulas = view
        .cells_by_column()
        .filter_map(|(pos, cell)| cell.formula.map(|formula| (pos, cell, formula)))
        .enumerate()
        .filter(|(ordinal, _)| ordinal % turns == turn);
    for (ordinal, (pos, cell, formula)) in formulas {
        let Some((text, shared)) = reader.text_in(view, pos, formula) else {
            part.unreadable |= matches!(formula, FormulaRef::Shared { .. });
            continue;
        };
        // A range of sheets may take in an inner target without naming it, so any range is read.
        let uppercased = SearchableText::new(&text);
        let names_target = uppercased.contains(&scope.mention);
        // A name that stands for other cells gives another result to the formulas that use it.
        let uses_moved_name = scope
            .moved_names
            .iter()
            .any(|name| uppercased.contains(name));
        let mentions = scope.is_edited(index)
            || names_target
            || uses_moved_name
            || (scope.inner
                && text.contains(':')
                && text.contains(pick_sheet_separator(scope.dialect)));
        let parsed = mentions
            .then(|| body(scope.dialect, &text))
            .flatten()
            .and_then(|source| parse_as_loaded(source, scope.dialect, scope.context()).ok())
            .map(keep_reference_errors);
        if mentions
            && parsed.is_none()
            && let Some(moved) = move_unreadable_references(scope, index, &text)
        {
            part.changes.push((
                ordinal,
                Rewrite {
                    sheet: index,
                    pos,
                    text: moved,
                    stale: cell.stale,
                    dirty: false,
                },
            ));
            continue;
        }
        if let Some(expression) = parsed {
            let after = scope.edits.iter().fold(
                scope.column_renames.renamed(expression.clone()),
                |current, edit| adjust_span(&current, scope.sheet_refs, index, *edit),
            );
            let dirty = is_dirtied(
                &expression,
                index,
                pos,
                scope.edits,
                scope.sheet_refs,
                scope.moved_names,
            );
            if after != expression || dirty {
                part.changes.push((
                    ordinal,
                    Rewrite {
                        sheet: index,
                        pos,
                        text: if after == expression {
                            text.into_owned()
                        } else {
                            text_of(scope.dialect, &after)
                        },
                        stale: cell.stale,
                        dirty,
                    },
                ));
                continue;
            }
        }
        if shared {
            part.members.push((
                ordinal,
                Rewrite {
                    sheet: index,
                    pos,
                    text: text.into_owned(),
                    stale: cell.stale,
                    dirty: false,
                },
            ));
        }
    }
    part
}

/// The text of a formula of the sheet at `index` that does not parse, with the references that can be read in it
/// moved by the edits of `scope`, or `None` when none moves. The text keeps the error it calculates to.
fn move_unreadable_references(scope: &Scope<'_>, index: usize, text: &str) -> Option<String> {
    let source = body(scope.dialect, text)?;
    let moved = rewrite_references(source, scope.dialect, scope.context(), &|expression| {
        scope
            .edits
            .iter()
            .fold(expression.clone(), |current, edit| {
                adjust_span(&current, scope.sheet_refs, index, *edit)
            })
    })?;
    Some(format!("{}{moved}", &text[..text.len() - source.len()]))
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

/// The columns of tables that a change gives other names, each as its table, the name it had and
/// the one a structured reference to it gets. A deletion gives a column that it takes the name of
/// the column of its table left where it was in the sheet, or `#REF!` when none is, as
/// `LibreOffice` has it.
#[derive(Default)]
struct ColumnRenames(Vec<(String, String, Option<String>)>);

/// Writes again the formulas, names and rules that read the columns that `changes` gives other
/// names, each as its table, the name it had and the one it gets; `sheet` has one of the tables.
pub(crate) fn rename_columns(
    workbook: &mut Workbook,
    sheet: usize,
    changes: &[(&str, &str, &str)],
) -> Result<(), Error> {
    let column_renames = ColumnRenames(
        changes
            .iter()
            .map(|&(table, old, new)| (table.to_owned(), old.to_owned(), Some(new.to_owned())))
            .collect(),
    );
    change_span(workbook, sheet, &[], &column_renames)
}

impl ColumnRenames {
    fn of(workbook: &Workbook, target: usize, runs: &[(u32, u32)]) -> Self {
        let mut columns = Vec::new();
        let Some(view) = workbook.sheets().nth(target) else {
            return Self(columns);
        };
        let deleted = |col: u32| {
            runs.iter()
                .any(|&(first, count)| (first..first + count).contains(&col))
        };
        let moved = |col: u32| {
            col - runs
                .iter()
                .filter(|(first, _)| *first < col)
                .map(|&(first, count)| count.min(col - first))
                .sum::<u32>()
        };
        for table in view.named_tables() {
            let (first, last) = table.area;
            let kept: Vec<(u32, &String)> = (first.col..=last.col)
                .zip(&table.columns)
                .filter(|(col, _)| !deleted(*col))
                .map(|(col, name)| (moved(col), name))
                .collect();
            let new = |col: u32| {
                deleted(col).then(|| {
                    kept.iter()
                        .find(|(at, _)| *at == col)
                        .map_or("#REF!", |(_, name)| name.as_str())
                        .to_owned()
                })
            };
            // A name is the column that the engine reads for it: by the names of the table
            // first, and then by the texts of the header cells.
            let names = (first.col..=last.col).zip(table.columns.iter().cloned());
            let headers = (first.col..=last.col).filter_map(|col| {
                let cell = view.get(CellPos {
                    row: first.row,
                    col,
                })?;
                match cell.value {
                    ValueRef::Text(text) if table.header => Some((col, text.to_owned())),
                    _ => None,
                }
            });
            for (col, name) in names.chain(headers) {
                columns.push((table.name.clone(), name, new(col)));
            }
        }
        Self(columns)
    }

    /// `expression` with its structured references reading the columns by their new names.
    fn renamed(&self, expression: sheetrs_formula::ast::Expr) -> sheetrs_formula::ast::Expr {
        if self.0.is_empty() {
            return expression;
        }
        rename_table_columns(&expression, &|table, column| {
            self.0
                .iter()
                .find(|(of, name, _)| is_same_name(of, table) && is_same_name(name, column))
                .and_then(|(_, _, new)| new.clone())
        })
    }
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
        .find_sheet_position(sheet)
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
    let column_renames = match axis {
        Axis::Columns => ColumnRenames::of(workbook, target, &runs),
        Axis::Rows => ColumnRenames::default(),
    };
    change_span(workbook, target, &edits, &column_renames)?;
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
        .find_sheet_position(sheet)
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
        &ColumnRenames::default(),
    )?;
    workbook.insert_lines(target, axis.line(), first, count)?;
    Ok(())
}

/// The names of the workbook as `edits` leave them, and the lowercase names whose cells change, and
/// so the formulas that use them: a name that moves, and one that a name which loses cells or grows
/// is part of.
fn names_after(
    workbook: &Workbook,
    dialect: Dialect,
    name_refs: &[&str],
    sheet_refs: &[&str],
    edits: &[Edit],
    column_renames: &ColumnRenames,
) -> (Vec<NamedExpression>, Vec<String>) {
    let mut moved_names: Vec<String> = Vec::new();
    let mut reading: Vec<String> = Vec::new();
    let mut parsed_names = Vec::with_capacity(workbook.names().len());
    let renamed: Vec<NamedExpression> = workbook
        .names()
        .iter()
        .map(|name| {
            let scope = name.scope.unwrap_or(0);
            let context = Context {
                names: name_refs,
                sheets: Some(sheet_refs),
            };
            let expression = parse_name_as_loaded(&name.expression, dialect, context)
                .ok()
                .map(keep_reference_errors);
            let rewritten = expression.as_ref().map(|expression| {
                let after = edits.iter().fold(
                    column_renames.renamed(expression.clone()),
                    |current, edit| adjust_span(&current, sheet_refs, scope, *edit),
                );
                let uppercased = uppercase_name(&name.name);
                if after != *expression {
                    moved_names.push(uppercased.clone());
                }
                let mut here = expression.clone();
                for edit in edits {
                    if reads_changed_cells(&here, sheet_refs, scope, *edit) {
                        reading.push(uppercased.clone());
                        break;
                    }
                    here = adjust_span(&here, sheet_refs, scope, *edit);
                }
                print(&after, dialect)
            });
            parsed_names.push((uppercase_name(&name.name), expression));
            NamedExpression {
                expression: rewritten.unwrap_or_else(|| name.expression.clone()),
                ..name.clone()
            }
        })
        .collect();
    reading.extend(
        column_renames
            .0
            .iter()
            .map(|(table, ..)| uppercase_name(table)),
    );
    // A structured reference keeps its text when the lines of its table change, so every formula
    // that reads a table of a sheet with deleted or inserted lines is calculated again.
    for edit in edits {
        if let Some(view) = workbook.sheets().nth(edit.sheet()) {
            reading.extend(
                view.named_tables()
                    .iter()
                    .map(|table| uppercase_name(&table.name)),
            );
        }
    }
    loop {
        let before = reading.len();
        for (name, expression) in &parsed_names {
            if !reading.contains(name)
                && expression
                    .as_ref()
                    .is_some_and(|expression| uses_name(expression, &reading))
            {
                reading.push(name.clone());
            }
        }
        if reading.len() == before {
            break;
        }
    }
    for name in reading {
        if !moved_names.contains(&name) {
            moved_names.push(name);
        }
    }
    (renamed, moved_names)
}

/// Writes again the formulas, names and frame of the workbook that read what the `edits` of the
/// sheet at index `target` move, the first edit first, and flags stale the formulas that
/// `LibreOffice` calculates again after them. The lines
/// themselves are moved by the caller.
fn change_span(
    workbook: &mut Workbook,
    target: usize,
    edits: &[Edit],
    column_renames: &ColumnRenames,
) -> Result<(), Error> {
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
    let (renamed, moved_names) = names_after(
        workbook,
        dialect,
        &name_refs,
        &sheet_refs,
        edits,
        column_renames,
    );
    let collected = collect(
        workbook,
        target,
        (edits, column_renames),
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
    frame::unfold_validations(workbook)?;
    for change in collected.rewrites {
        workbook.set_formula_text(change.sheet, change.pos, &change.text, change.stale)?;
        if change.dirty {
            workbook.mark_formula_stale(change.sheet, change.pos)?;
        }
    }
    for index in collected.unshared {
        workbook.drop_shared_groups(index)?;
    }
    let rewrite_text = |edit: Edit| {
        let (sheet_refs, name_refs) = (&sheet_refs, &name_refs);
        move |formula: &str| {
            let context = Context {
                names: name_refs,
                sheets: Some(sheet_refs),
            };
            parse_as_loaded(formula, Dialect::Ooxml, context).map_or_else(
                |_| formula.to_owned(),
                |expression| {
                    let expression = keep_reference_errors(expression);
                    let renamed = column_renames.renamed(expression.clone());
                    let after = adjust_span(&renamed, sheet_refs, target, edit);
                    if after == expression {
                        formula.to_owned()
                    } else {
                        print(&after, Dialect::Ooxml)
                    }
                },
            )
        }
    };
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
    let context = Context {
        names: &name_refs,
        sheets: Some(&sheet_refs),
    };
    rewrite_rules(workbook, context, &|expression, current| {
        edits
            .iter()
            .fold(column_renames.renamed(expression.clone()), |after, edit| {
                adjust_span(&after, &sheet_refs, current, *edit)
            })
    })?;
    change_elsewhere(
        workbook,
        target,
        (edits, column_renames),
        &sheet_refs,
        &name_refs,
    )
}

/// Writes again the formulas that read what the `edits` of the sheet at index `target` move among
/// those that the package keeps as text outside the XML of that sheet: the conditional formats and
/// validations of the other sheets, and the defined names that the model does not hold.
fn change_elsewhere(
    workbook: &mut Workbook,
    target: usize,
    (edits, column_renames): (&[Edit], &ColumnRenames),
    sheet_refs: &[&str],
    name_refs: &[&str],
) -> Result<(), Error> {
    // `current` is the sheet of the formula, whose references without one read it.
    let moved = |formula: &str, current: usize| {
        let context = Context {
            names: name_refs,
            sheets: Some(sheet_refs),
        };
        let Ok(expression) = parse_as_loaded(formula, Dialect::Ooxml, context) else {
            return formula.to_owned();
        };
        let expression = keep_reference_errors(expression);
        let after = edits
            .iter()
            .fold(column_renames.renamed(expression.clone()), |after, edit| {
                adjust_span(&after, sheet_refs, current, *edit)
            });
        if after == expression {
            formula.to_owned()
        } else {
            print(&after, Dialect::Ooxml)
        }
    };
    for index in 0..sheet_refs.len() {
        workbook.edit_sheet_opaque(index, |opaque| {
            let tail = String::from_utf8_lossy(&opaque.frame.tail);
            let rewrite = |formula: &str| moved(formula, index);
            // Those of the sheet of the lines moved with the rest of its XML, but for the ones
            // of its extensions.
            let written = if index == target && !edits.is_empty() {
                tail.to_string()
            } else {
                frame::rewrite_formulas(&tail, &rewrite)
            };
            let written = frame::rewrite_tagged(&written, "xm:f", &rewrite);
            if written != tail {
                opaque.frame.tail = written.into_bytes();
            }
        })?;
    }
    // A chart and a defined name of the package name their sheets, so they are in none.
    let unplaced = |formula: &str| moved(formula, usize::MAX);
    let placed = |formula: &str, sheet: Option<usize>| moved(formula, sheet.unwrap_or(usize::MAX));
    frame::rewrite_package_readers(workbook, &placed, &|sheet, range| {
        if !sheet_refs
            .get(target)
            .is_some_and(|name| is_same_name(name, sheet))
        {
            return None;
        }
        let quoted = format!("'{}'!{range}", sheet.replace('\'', "''"));
        let after = unplaced(&quoted);
        let (_, after_range) = after.rsplit_once('!')?;
        (after != quoted && !after.contains("#REF"))
            .then(|| (sheet.to_owned(), after_range.to_owned()))
    });
    if let Some(package) = workbook.opaque() {
        let names: Vec<String> = package
            .defined_names
            .iter()
            .map(|element| frame::rewrite_element_text(element, &unplaced))
            .collect();
        if names != package.defined_names {
            let mut package = package.clone();
            package.defined_names = names;
            workbook.set_opaque(package);
        }
    }
    Ok(())
}

// A target without threads cannot start the second thread that these tests compare with one.
#[cfg(all(test, not(target_family = "wasm")))]
mod tests {
    use sheetrs_core::{Cell, Formula, Value};

    use super::*;

    /// A sheet whose formulas read the columns that are deleted and the ones that are not, with a
    /// shared group, and a second sheet that reads the first.
    fn crowded() -> Workbook {
        let mut workbook = Workbook::new();
        let cell = |formula: String| Cell {
            value: Value::Number(0.0),
            formula: Some(Formula::Text(formula)),
            stale: false,
        };
        let mut first = workbook.sheet_builder("S1");
        for row in 0..400_u32 {
            let rows = row + 1;
            for (col, text) in [
                (0, format!("D{rows}+1")),
                (1, format!("SUM(C{rows}:F{rows})")),
                (2, format!("A{rows}*2")),
                (5, format!("$B$1+G{rows}")),
                (6, format!("COLUMN()+A{rows}")),
            ] {
                first
                    .set(CellPos { row, col }, &cell(text))
                    .expect("a formula");
            }
        }
        first.finish();
        let mut second = workbook.sheet_builder("S2");
        for row in 0..100_u32 {
            second
                .set(
                    CellPos { row, col: 0 },
                    &cell(format!("S1!D{}+S1!B{}", row + 1, row + 1)),
                )
                .expect("a formula");
        }
        second.finish();
        workbook
    }

    #[test]
    fn the_threads_that_read_the_formulas_find_what_one_thread_finds() {
        let workbook = crowded();
        let sheet_names: Vec<String> = workbook
            .sheets()
            .map(|view| view.name().to_owned())
            .collect();
        let sheet_refs: Vec<&str> = sheet_names.iter().map(String::as_str).collect();
        let edits = [Edit::delete(0, FormulaAxis::Columns, 3, 2)];
        let scope = Scope {
            target: 0,
            edits: &edits,
            dialect: Dialect::Ooxml,
            sheet_refs: &sheet_refs,
            name_refs: &[],
            moved_names: &[],
            column_renames: &ColumnRenames::default(),
            inner: false,
            mention: "s1".to_owned(),
        };
        let found = |threads: usize| {
            workbook
                .sheets()
                .enumerate()
                .map(|(index, view)| {
                    let scanned = scan_sheet(&scope, &view, index, threads);
                    let keep = |rewrites: Vec<Rewrite>| {
                        rewrites
                            .into_iter()
                            .map(|change| {
                                (
                                    change.sheet,
                                    change.pos,
                                    change.text,
                                    change.stale,
                                    change.dirty,
                                )
                            })
                            .collect::<Vec<_>>()
                    };
                    (
                        keep(scanned.changes),
                        keep(scanned.members),
                        scanned.unreadable,
                    )
                })
                .collect::<Vec<_>>()
        };
        let one = found(1);
        assert!(one.iter().any(|(changes, _, _)| changes.len() > 100));
        assert_eq!(one, found(2));
    }
}
